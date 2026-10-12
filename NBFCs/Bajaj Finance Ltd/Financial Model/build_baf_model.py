# -*- coding: utf-8 -*-
"""
Builds "Bajaj Finance - Financial Model.xlsx"
Mirrors the structure / mechanics of the companion Northern Arc Capital, Manappuram
Finance, Sundaram Finance and Muthoot Finance models (9 tabs: Executive Summary,
Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality,
Capital Adequacy), adapted to Bajaj Finance Ltd's actual STANDALONE disclosure set
(a diversified deposit-taking NBFC - Upper Layer; single Ind AS 108 operating segment).

Real data: BAF_Financial_Data_Extract.md (this folder), sourced from the FY2024 &
FY2026 Annual Reports (standalone Ind-AS), the Q1FY26-Q1FY27 investor presentations
and the Q1FY27 earnings-call summary - all local source PDFs.

FY23A-FY26A audited standalone actuals (hardcoded) + FY27E-FY30E forecast (driven).
Rs Crore on every tab EXCEPT 'Ratios' which is Rs Million (= Cr x 10).
Bajaj Finance reports natively in Rs Crore (no restatement needed).
STANDALONE is the modelling basis; CONSOLIDATED (which adds Bajaj Housing Finance +
Bajaj Financial Securities) is a MEMO only.
The script rebuilds the ENTIRE workbook from scratch on every run; a live CMP typed
into Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Bajaj Finance - Financial Model.xlsx"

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
    ws = wb.create_sheet(name); ws.column_dimensions['A'].width = 54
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
note(ws, 2, 'Standalone audited Ind-AS (Bajaj Finance reports natively in Rs Crore). Line sequence follows the Company\'s own operating flow (Interest Income -> Finance Costs -> NII -> Non-Interest Income -> Net Total Income -> Operating Expenses -> PPOP -> Impairment -> PBT before exceptionals -> Exceptional Items -> PBT -> Tax -> PAT). NOTE Bajaj Finance\'s "Operating Expenses" INCLUDE Fees & Commission Expense (recovery / credit-guarantee / DSA costs) alongside employee, depreciation and other expenses; Net Total Income = Total Income - Finance Costs. FY23A-FY26A hardcoded audited actuals [AR24 p.244; AR26 p.275; Q4FY26 PPT p.48]. FY27E-FY30E every sub-line individually driven. Single Ind AS 108 operating segment ("financing in India") [AR26 p.325 note 39] - no segment P&L; business-line AUM detail is on the Segment Profile tab. PRESENTATION BREAK: from AR26 the Company moved recoveries against written-off loans (Rs 786 Cr FY26 / Rs 856 Cr FY25) from Other Operating Income into Impairment; FY23A/FY24A are on the OLD basis (each year shown as filed).')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fees & Commission Income (service/admin, value-added, foreclosure, distribution)')
label(ws, 14, 'Fees & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain on Fair Value Changes')
label(ws, 16, 'Net Gain on FV Changes Growth (%, YoY) - drives row 15')
label(ws, 17, 'Other Non-Interest Income (assigned-loan income + sale of services + other op. + other)')
label(ws, 18, 'Other Non-Interest Income Rate (%, of PRIOR-period Total Assets) - drives row 17')
label(ws, 19, 'Total Non-Interest & Other Income', bold=True)
label(ws, 20, 'Total Non-Interest & Other Income Growth (%, YoY)')

label(ws, 22, 'Net Total Income (NTI = NII + Non-Interest & Other Income)', bold=True)
label(ws, 23, 'Net Total Income Growth (%, YoY)')

section(ws, 25, '3. Operating Expenses (Bajaj Finance definition - incl. Fees & Commission Expense)')
label(ws, 26, 'Employee Benefits Expense')
label(ws, 27, 'Fees & Commission Expense (recovery costs, credit-guarantee fees, DSA commission)')
label(ws, 28, 'Other Expenses (IT, travel, advertisement, communication, CSR, rent)')
label(ws, 29, 'Depreciation & Amortisation')
label(ws, 30, 'Total Operating Expenses', bold=True)
label(ws, 31, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 32, 'Opex to Net Total Income (%) = Total Opex / NTI')
label(ws, 33, 'Opex to Average Assets (%) = Total Opex / Average Total Assets')

label(ws, 35, 'Pre-Provisioning Operating Profit (PPOP = NTI - Total Opex)', bold=True)
label(ws, 36, 'PPOP Growth (%, YoY)')

label(ws, 38, 'Impairment on Financial Instruments (Loan Losses & Provisions)')
label(ws, 39, 'Impairment Growth (%, YoY)')
label(ws, 40, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 42, 'Profit Before Exceptional Items & Tax', bold=True)
label(ws, 43, 'PBT (pre-exceptional) Growth (%, YoY)')
label(ws, 44, 'Exceptional Items (net) - gain on sale of BHFL shares less New Labour Codes charge')
label(ws, 45, 'Profit Before Tax (PBT)', bold=True)
label(ws, 46, 'PBT Growth (%, YoY)')

section(ws, 48, 'Tax')
label(ws, 49, 'Current Tax (incl. earlier years)')
label(ws, 50, 'Deferred Tax (credit)/charge')
label(ws, 51, 'Total Tax Expense', bold=True)
label(ws, 52, 'Effective Tax Rate (%) = Tax / PBT')

label(ws, 54, 'Profit After Tax (PAT)', bold=True)
label(ws, 55, 'yoy PAT growth (%)')

# ---- historical actuals (Rs Cr, audited standalone) ----
hist_ii  = [30141.84, 40782.76, 51548.57, 61357.11]
hist_fc  = [9285.23, 13843.44, 18436.31, 21416.98]
hist_fee = [4207.20, 5007.41, 5640.87, 7318.78]
hist_fv  = [207.85, 138.85, 344.00, 336.93]
hist_oni = [1132.92, 1016.96, 1030.23, 841.13]     # sale of svc + OOI + other income (+ assigned from FY25)
hist_emp = [4614.35, 5849.47, 6907.28, 8285.80]
hist_fce = [1934.38, 1959.08, 2599.79, 3649.97]    # fees & commission EXPENSE
hist_oex = [2464.11, 3039.59, 3639.64, 3763.65]
hist_dep = [443.77, 629.13, 821.98, 942.19]
hist_imp = [3066.46, 4572.19, 7026.69, 9289.84]
hist_exc = [0.0, 0.0, 2544.11, 1166.38]            # FY26 = 1416.38 gain - 250.00 labour codes
hist_ct  = [3593.00, 4436.00, 5104.03, 6230.00]
hist_dt  = [-1.23, -27.03, -89.44, -361.97]
for c, v in zip(HIST, hist_ii): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc): put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fv): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_oni): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_emp): put(ws, f'{c}26', v)
for c, v in zip(HIST, hist_fce): put(ws, f'{c}27', v)
for c, v in zip(HIST, hist_oex): put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_imp): put(ws, f'{c}38', v)
for c, v in zip(HIST, hist_exc): put(ws, f'{c}44', v)
for c, v in zip(HIST, hist_ct): put(ws, f'{c}49', v)
for c, v in zip(HIST, hist_dt): put(ws, f'{c}50', v)

# subtotals / ratios for every column
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}19', f'={c}13+{c}15+{c}17', 'formula', bold=True)
    put(ws, f'{c}22', f'={c}9+{c}19', 'formula', bold=True)
    put(ws, f'{c}30', f'=SUM({c}26:{c}29)', 'formula', bold=True)
    put(ws, f'{c}35', f'={c}22-{c}30', 'formula', bold=True)
    put(ws, f'{c}42', f'={c}35-{c}38', 'formula', bold=True)
    put(ws, f'{c}45', f'={c}42+{c}44', 'formula', bold=True)
    put(ws, f'{c}51', f'={c}49+{c}50', 'formula', bold=True)
    put(ws, f'{c}54', f'={c}45-{c}51', 'formula', bold=True)
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/{p}19-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'=IFERROR({c}22/{p}22-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=IFERROR({c}30/{p}30-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR({c}35/{p}35-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}39', f'=IFERROR({c}38/{p}38-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}43', f'=IFERROR({c}42/{p}42-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}46', f'=IFERROR({c}45/{p}45-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR({c}54/{p}54-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}30/{c}22,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}30/AVERAGE(BS!{p}25,BS!{c}25),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}40', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}52', f'=IFERROR({c}51/{c}45,"n/m")', 'formula', numfmt=PCTFMT)

# historical implied driver rows (C,D,E) - computed OUTPUT
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/BS!{p}25,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 57, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by the Segment Profile tab\'s blended-yield and instrument-cost-of-funds builds (Sections 2 & 3 there) - the LIVE drivers, each calibrated so model = audited to ~100% for FY24A-FY26A. FY24A-26A columns on rows 14/16/18 show the historical IMPLIED rate as a computed OUTPUT (FY23A/col B blank - no FY22A base in this model). Exceptional Items (row 44): FY25A +Rs 2,544 Cr and FY26A +Rs 1,416 Cr gains on selling Bajaj Housing Finance shares (IPO OFS / open-market MPS trade), less a Rs 250 Cr FY26 New Labour Codes past-service gratuity charge [AR26 p.325 note 37]. Forecast exceptional = 0 (a further BHFL sell-down from 86.7% to the 75% MPS floor is likely but is treated as a MEMO, not modelled). Effective tax FY26A 24.8% (statutory 25.17%; the BHFL capital gain is taxed at 14.30% which pulls the blend down) - forecast held at 24.8-25.0%; deferred tax forecast 0.')

section(ws, 59, 'Memo: Audited Gross Totals & Presentation Bridge')
label(ws, 60, 'Total Revenue from Operations (memo, audited Ind-AS)')
label(ws, 61, 'Total Income (memo, audited Ind-AS)')
label(ws, 62, 'Net Total Income (NTI) - Bajaj Finance disclosed (post presentation change)')
hist_trevops = [35684.44, 46938.80, 58523.57, 69850.79]
hist_totinc  = [35689.81, 46945.98, 58563.67, 69853.95]
hist_nti_disc = [None, None, 40128.0, 48437.0]
for c, v in zip(HIST, hist_trevops): put(ws, f'{c}60', v)
for c, v in zip(HIST, hist_totinc):  put(ws, f'{c}61', v)
for c, v in zip(HIST, hist_nti_disc):
    if v is not None: put(ws, f'{c}62', v)
for c in FCST:
    put(ws, f'{c}60', f'={c}5+{c}13+{c}15+{c}17', 'formula')
    put(ws, f'{c}61', f'={c}60', 'formula')
    put(ws, f'{c}62', f'={c}22', 'formula')
note(ws, 63, 'Rows 60/61 are the audited Ind-AS "Total Revenue from Operations" / "Total Income" lines (FY23A-26A hardcoded as filed - they tie exactly). Row 62 is Bajaj Finance\'s own disclosed standalone "Net Total Income" (post the AR26 presentation change that nets written-off recoveries out of NTI); the model\'s NTI (row 22) is built from the P&L lines as filed each year, so for FY25A/FY26A model NTI runs ~Rs 0.8-0.9k Cr ABOVE the disclosed figure (the recoveries sit in Other Non-Interest Income here rather than being netted against Impairment). Ratios tab keys off model NTI (row 22) consistently across all years.')

section(ws, 65, 'Dividend Data (FY2023A-26A audited)')
label(ws, 66, 'Equity Dividend for the Year (Rs Cr, as declared)')
label(ws, 67, 'Payout Ratio (%, of PAT)')
label(ws, 68, 'Dividend Per Share (Rs, on restated Re 1 FV)')
hist_divp = [1811.0, 2717.0, 3477.0, 3730.0]
for c, v in zip(HIST, hist_divp): put(ws, f'{c}66', v)
for c in ALLC:
    put(ws, f'{c}67', f'=IFERROR({c}66/{c}54,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}68', f'=IFERROR({c}66/BS!{c}7,"n/m")', 'formula')
    if c in FCST:
        put(ws, f'{c}66', f'=BS!{c}51*{c}54', 'formula')
note(ws, 69, 'Dividend per equity share (restated to Re 1 FV for the FY26 split + 4:1 bonus): FY23 ~Rs 3.00 / FY24 ~Rs 4.40 / FY25 Rs 5.60 / FY26 Rs 6.00 (incl. a Rs 0.60 special payout from the BHFL-share-sale gain) [AR26 SOCIE p.277; Q4FY26 PPT p.24]. Payout ~13-21% of PAT. FY27E-30E modelled at a 14-16% payout (BS tab row 51). Declared-for-the-year amount differs from cash "dividend paid" in the year due to timing.')

section(ws, 71, 'Per-Share Data (linked from BS, restated Re 1 FV)')
label(ws, 72, 'Weighted-avg Shares Outstanding (Cr, restated Re 1 FV)')
label(ws, 73, 'EPS (Rs)')
for c in ALLC:
    put(ws, f'{c}72', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}73', f'={c}54/{c}72', 'formula')

section(ws, 75, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 76, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 77, 'Net Gain on FV Changes Growth (%, YoY)')
label(ws, 78, 'Other Non-Interest Income (%, of PRIOR-period Total Assets)')
label(ws, 79, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 80, 'Depreciation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 81, 'Fees & Commission Expense (%, of Average Gross Advances)')
label(ws, 82, 'Target Opex to Net Total Income (%) - solves "Other Expenses" residual')
label(ws, 83, 'Credit Cost / Impairment (%, of Average Gross Advances)')
label(ws, 84, 'Effective Tax Rate (%, of PBT)')
fee_g    = [0.16, 0.15, 0.14, 0.13]
fv_g     = [0.05, 0.05, 0.05, 0.05]
oni_r    = [0.0020, 0.0020, 0.0020, 0.0020]
emp_rate = [0.0200, 0.0195, 0.0190, 0.0186]
dep_rate = [0.26, 0.25, 0.24, 0.24]
fce_rate = [0.0100, 0.0098, 0.0096, 0.0094]
opexnti  = [0.3400, 0.3360, 0.3320, 0.3280]
cc_rate  = [0.0230, 0.0215, 0.0205, 0.0200]
tax_rate = [0.2480, 0.2500, 0.2500, 0.2500]
for c, v in zip(FCST, fee_g):    put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_g):     put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, oni_r):    put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, emp_rate): put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}80', v, numfmt=PCTFMT)
for c, v in zip(FCST, fce_rate): put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, opexnti):  put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}84', v, numfmt=PCTFMT)
note(ws, 86, 'All FY27E-30E drivers are MODELLED and calibrated to Bajaj Finance\'s FY24A-26A history plus the Q4FY26 / Q1FY27 management guidance: Fees & Commission Income +13-16% (grows a touch faster than the book on cross-sell / insurance distribution - FY26A +30%); Employee cost ~2.0% of prior assets easing on AI operating leverage (FINAI: AI unit 230 -> 400 staff, digital-platforms +300); Depreciation ~25% of prior Fixed Assets (heavy internally-generated-software capitalisation). "Other Expenses" (row 28) is the RESIDUAL that makes Total Opex hit the target Opex-to-NTI (row 82): 34.0% -> 32.8%, i.e. ~30-40 bps/yr improvement, matching management\'s "25-40 bps Opex/NTI improvement" guidance. Fees & Commission Expense ~1.0% of average advances (recovery + credit-guarantee costs scale with the book). Credit Cost 2.30% -> 2.00% of average gross advances: FY26A was ~2.7% (incl. the Rs 1,406 Cr Q3 accelerated-ECL overlay + Rs 142 Cr Q4 macro overlay); management is "optimistic about the credit cost outlook for FY27" as the risk-pruning actions in MSME season out, but the model keeps a conservative glide rather than snapping to the pre-overlay ~1.9%. Tax 24.8-25.0%.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS, summarised to model lines. FY23A-FY26A hardcoded [AR24 p.242-243; AR26 p.273-274]; each historical column ties EXACTLY to reported Total Assets. FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 27) = exactly 0.00 every forecast year. Bajaj Finance is a DEPOSIT-TAKING NBFC - "Deposits" (row 12, ~21% of borrowings) is shown separately from wholesale "Borrowings" (row 11 = Debt Securities + Borrowings other than debt securities + Subordinated liabilities).')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital (as reported; FV Rs 2 to FY24, Re 1 from FY25)')
label(ws, 7, 'Weighted-avg Shares Outstanding (Cr, restated Re 1 FV, post split + 4:1 bonus)')
label(ws, 8, 'Other Equity (Reserves & Surplus)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Borrowings (Debt Securities + Borrowings other than debt securities + Subordinated)')
label(ws, 12, 'Deposits (public + corporate term deposits)')
label(ws, 13, 'Total Borrowings & Deposits', bold=True)
label(ws, 14, 'Other Liabilities & Provisions (payables + other fin. liab. + provisions + tax + non-fin.)')
label(ws, 15, 'Total Liabilities & Equity', bold=True)
hist_esc = [120.89, 123.60, 124.17, 621.79]
hist_sh  = [603.98, 610.00, 618.64, 621.41]     # weighted-avg basic shares, restated to Re 1 FV (post FY26 split + 4:1 bonus) - ties EPS to as-reported
hist_oe  = [51372.24, 71886.93, 87871.54, 102500.55]
hist_bor = [117194.84, 160411.99, 203852.08, 254332.84]   # debt securities + borrowings-other + subordinated
hist_dep = [44489.79, 59966.66, 71365.52, 68485.55]
hist_olp = [3346.99, 4225.27, 4656.25, 6262.58]
for c, v in zip(HIST, hist_esc): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_sh): put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_oe): put(ws, f'{c}8', v)
for c, v in zip(HIST, hist_bor): put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}12', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}14', v)
for c in ALLC:
    put(ws, f'{c}9', f'={c}6+{c}8', 'formula', bold=True)
    put(ws, f'{c}13', f'={c}11+{c}12', 'formula', bold=True)
    put(ws, f'{c}15', f'={c}9+{c}13+{c}14', 'formula', bold=True)

section(ws, 17, 'Assets')
label(ws, 18, 'Loans (Net Advances, net of ECL)')
label(ws, 19, 'Investments (Gsec / liquidity book + investment in subsidiaries at cost)')
label(ws, 20, 'Fixed Assets (PP&E + CWIP + Intangibles + Intangibles under development)')
label(ws, 21, 'Other Assets (derivative asset + receivables + other fin. + current & deferred tax + other non-fin.)')
label(ws, 22, 'Cash & Bank Balances (balancing item)')
label(ws, 23, 'Total Assets', bold=True)
hist_loan = [179097.12, 243334.43, 304359.16, 367225.96]
hist_inv  = [28737.85, 37153.36, 41716.23, 38074.37]
hist_fa   = [2226.44, 3102.52, 3613.85, 3843.56]
hist_oa   = [3143.88, 3591.88, 5724.93, 9953.60]
hist_cash = [3319.46, 9432.26, 12455.39, 13105.82]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_inv): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_fa): put(ws, f'{c}20', v)
for c, v in zip(HIST, hist_oa): put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}22', v)
for c in ALLC:
    put(ws, f'{c}23', f'=SUM({c}18:{c}22)', 'formula', bold=True)
label(ws, 25, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 26, 'Average Total Assets (Rs Cr)')
label(ws, 27, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}25', f'={c}18+{c}19', 'formula')
    put(ws, f'{c}26', f'=AVERAGE({p}23,{c}23)' if c != 'B' else f'={c}23', 'formula')
    put(ws, f'{c}27', f'={c}23-{c}15', 'check', numfmt=NUMFMT0)
note(ws, 28, 'Summary lines aggregate the audited sub-items. Borrowings (row 11) = Debt securities (listed NCDs Rs 114,435 Cr + commercial paper Rs 19,092 Cr at Mar-26) + Borrowings other than debt securities (bank term loans + DFI + CC/OD + WCDL + TREPs + repo + securitisation + External Commercial Borrowing USD 2,415 mn, fully hedged) + Subordinated Tier-II NCDs. Deposits (row 12) = public deposits Rs 39,380 Cr + corporate/other term deposits Rs 29,106 Cr at Mar-26. Other Liabilities & Provisions (row 14) = trade/other payables + other financial liabilities + provisions + current-tax & other non-financial liabilities + derivative liability. Fixed Assets = PP&E + capital WIP + intangibles + intangibles under development. Other Assets = derivative financial-instrument asset (Rs 2,385 Cr FY26A - MTM on the USD-ECB hedge; Rs 202 Cr FY25A) + trade receivables + other financial assets + current-tax asset + deferred-tax asset + other non-financial assets. Each FY23A-26A column ties to reported Total Assets to the rupee. FY27E-30E: Cash & Bank is the balancing plug; CHECK = 0.00 every year.')

section(ws, 30, 'Memo: Borrowing Mix (%, of Total Borrowings & Deposits) - FY26A (Mar-26)')
label(ws, 31, 'Money Markets (NCDs + CP + TREPs + Repo + Sub-debt) %')
label(ws, 32, 'Banks (term loans + DFI + CC/OD + WCDL + securitisation) %')
label(ws, 33, 'External Commercial Borrowing (ECB) %')
label(ws, 34, 'Deposits %')
put(ws, 'E31', 0.47, numfmt=PCTFMT); put(ws, 'E32', 0.25, numfmt=PCTFMT)
put(ws, 'E33', 0.07, numfmt=PCTFMT); put(ws, 'E34', 0.21, numfmt=PCTFMT)
note(ws, 35, 'Standalone borrowing mix Mar-26 [Q4FY26 PPT p.40]: Money Markets 47% : Banks 25% : ECB 7% : Deposits 21%, total Rs 322,818 Cr. Q1FY27 48 : 25 : 7 : 20, total Rs 348,475 Cr. Deposits ~20-21% of standalone borrowings is a structural cost advantage. The instrument cost-of-funds build (Segment Profile Section 3) works off the four-bucket Debt-Securities / Borrowings-other / Deposits / Subordinated split visible on this tab.')

section(ws, 37, 'Memo: Credit Ratings (Q4FY26 / AR26 p.373)')
label(ws, 38, 'Domestic Long-Term (NCD / bank / sub-debt / fixed deposit)')
label(ws, 39, 'Domestic Short-Term (CP / bank)')
label(ws, 40, 'International (S&P Global / Moody\'s)')
ws['E38'] = 'AAA/Stable - CRISIL, ICRA, CARE & India Ratings (all four)'
ws['E39'] = 'A1+ - CRISIL, ICRA, CARE & India Ratings (all four)'
ws['E40'] = "S&P BBB/Stable, A-2 (upgraded 14-Aug-25) ; Moody's Baa3 CFR/Stable"
for r in (38, 39, 40): ws[f'E{r}'].font = f_input()
note(ws, 41, 'Bajaj Finance carries the top domestic rating (AAA/Stable) from all four agencies for every long-term programme including the fixed-deposit programme - this AAA plus the deposit franchise is the core funding-cost edge. S&P upgraded the international rating to BBB/Stable/A-2 (from BBB-/Positive/A-3) on 14-Aug-2025; Moody\'s assigned a fresh Baa3 Corporate Family Rating (Stable).')

section(ws, 43, 'Memo: Market Reference')
label(ws, 44, 'BSE / NSE Scrip Code')
label(ws, 45, 'FV per share (Rs)')
ws['E44'] = 'BSE 500034 / NSE BAJFINANCE'; ws['E44'].font = f_input()
ws['E45'] = 'Re 1 (post 1:2 split + 4:1 bonus, FY26)'; ws['E45'].font = f_input()
note(ws, 46, 'The Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds); enter a live quote for P/E, P/BV, P/ABV and dividend yield. All per-share data in this model is on the restated Re-1 face value (post the FY26 stock split and 4:1 bonus issue).')

section(ws, 48, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 49, 'Net Advances Growth Rate (%, YoY)')
label(ws, 50, 'Total Borrowings & Deposits / Net Advances Multiple (x)')
label(ws, 51, 'Dividend Payout Ratio (%)')
label(ws, 52, 'Deposits Share of Total Borrowings & Deposits (%)')
label(ws, 53, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 54, 'Investments (% of Total Borrowings & Deposits)')
label(ws, 55, 'Other Assets (% of Net Advances)')
label(ws, 56, 'Fixed Assets Capex Growth Rate (% p.a., before depreciation)')
label(ws, 58, 'Face Value (Rs)')
put(ws, 'B58', 1)
loan_g   = [0.24, 0.22, 0.20, 0.18]
bor_mult = [0.880, 0.880, 0.885, 0.890]
div_pay  = [0.14, 0.15, 0.15, 0.16]
dep_shr  = [0.21, 0.22, 0.22, 0.23]
olp_pct  = [0.017, 0.017, 0.017, 0.017]
inv_pct  = [0.115, 0.115, 0.115, 0.115]
oa_pct   = [0.020, 0.020, 0.020, 0.020]
fa_g     = [0.12, 0.11, 0.10, 0.10]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}49', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}50', v, numfmt=XRAT)
for c, v in zip(FCST, div_pay):  put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_shr):  put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}56', v, numfmt=PCTFMT)
note(ws, 60, 'Net Advances growth: FY26A actual +20.7% (BS Loans 304,359 -> 367,226; standalone AUM +21%). Consolidated long-term guidance corridor is 23-25% AUM growth; the model runs the STANDALONE book at 24% (FY27E) tapering to 18% (FY30E) as the ~Rs 3.7 lakh Cr base compounds. Borrowings+Deposits / Net Advances multiple ~0.88x (FY26A 0.879x) keeps standalone leverage in the observed ~4.3-4.9x band. Deposits share of the funding stack drifts up 21% -> 23% (deposit franchise grows a shade faster than wholesale). Investments ~11.5% of the funding base (Gsec/SLR + liquidity buffer + Rs ~10,600 Cr investment in subsidiaries held at cost, which is roughly constant). Other Liabilities anchored to the FY26A ratio of Net Advances. Other Assets normalised to ~2.0% of Net Advances (FY26A was 2.7%, inflated by the Rs 2,385 Cr derivative MTM). Fixed Assets +10-12%/yr capex net of depreciation. Cash & Bank is the balancing plug (FY26A ~3.0% of assets) and stays positive (~2-4% of assets) across the forecast.')

# forecast BS formulas
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7', f'={p}7', 'formula')
    put(ws, f'{c}6', f'={c}7*$B$58', 'formula')
    put(ws, f'{c}8', f'={p}8+PL!{c}54-PL!{c}66', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}49)', 'formula')
    put(ws, f'{c}13', f'={c}50*{c}18', 'formula')
    put(ws, f'{c}12', f'={c}52*{c}13', 'formula')
    put(ws, f'{c}11', f'={c}13-{c}12', 'formula')
    put(ws, f'{c}14', f'={c}53*{c}18', 'formula')
    put(ws, f'{c}19', f'={c}54*{c}13', 'formula')
    put(ws, f'{c}20', f'={p}20*(1+{c}56)-PL!{c}29', 'formula')
    put(ws, f'{c}21', f'={c}55*{c}18', 'formula')
    put(ws, f'{c}22', f'={c}15-{c}18-{c}19-{c}20-{c}21', 'formula')

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'BUSINESS-LINE AUM, YIELD & FUNDING PROFILE (Bajaj Finance reports ONE segment - "financing in India" - under Ind AS 108; business-line detail is company MIS / investor deck)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Business-Line AUM Composition (company MIS / investor deck; consolidated group unless noted)')
label(ws, 5, 'BFL Standalone AUM (Rs Cr, period-end)')
label(ws, 6, 'BFL Standalone AUM Growth (%, YoY)')
label(ws, 7, 'Standalone AUM / BS Net Advances (%, memo tie)')
label(ws, 8, 'Consolidated Group AUM (Rs Cr, period-end)')
label(ws, 9, 'of which Bajaj Housing Finance AUM (Rs Cr)')
bfl_aum = [181800, 246900, 308832, 372986]   # AUF + ~1.5% off-book; FY25/FY26 as per Q4FY26 PPT p.47
con_aum = [None, None, 416661, 509975]
bhf_aum = [69228, 91370, 114684, 140706]
for c, v in zip(HIST, bfl_aum): put(ws, f'{c}5', v, numfmt=NUMFMT0)
for c, v in zip(HIST, con_aum):
    if v is not None: put(ws, f'{c}8', v, numfmt=NUMFMT0)
for c, v in zip(HIST, bhf_aum): put(ws, f'{c}9', v, numfmt=NUMFMT0)
for c in HIST:
    put(ws, f'{c}6', f'=IFERROR({c}5/{prev_col(c)}5-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}7', f'=IFERROR({c}5/BS!{c}18,"n/a")', 'formula', numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}5', f"=+'Disbursement-AUM'!{ {'F':'C','G':'D','H':'E','I':'F'}[c] }7", 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}6', f'={c}5/{prev_col(c)}5-1', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}7', f'=IFERROR({c}5/BS!{c}18,"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 11, '   Consolidated AUM by business line - 31 Mar 2026 (Rs Cr) [Q4FY26 PPT p.64]')
seg_rows = [
 (12, '2W & 3W Finance (captive + open market)', 12612, 0.025),
 (13, 'Urban Sales Finance', 37430, 0.073),
 (14, 'Urban B2C Loans (personal / salaried)', 104485, 0.205),
 (15, 'Rural Sales Finance', 10559, 0.021),
 (16, 'Rural B2C Loans', 25234, 0.050),
 (17, 'MFI Lending', 2198, 0.004),
 (18, 'Gold Loans', 17831, 0.035),
 (19, 'MSME Lending', 51570, 0.101),
 (20, 'CV & Tractor Finance', 3881, 0.009),
 (21, 'Car Loans', 15011, 0.029),
 (22, 'Commercial Lending', 33839, 0.066),
 (23, 'Loan Against Securities', 33247, 0.065),
 (24, 'Mortgages (incl. Bajaj Housing Finance)', 162077, 0.318),
]
for r, lab, aum, mix in seg_rows:
    label(ws, r, '   ' + lab)
    put(ws, f'E{r}', aum, numfmt=NUMFMT0)
    put(ws, f'F{r}', mix, numfmt=PCTFMT)
label(ws, 25, '   Total Consolidated AUM', bold=True)
put(ws, 'E25', '=SUM(E12:E24)', 'formula', numfmt=NUMFMT0, bold=True)
put(ws, 'F25', '=SUM(F12:F24)', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 26, 'Column E = consolidated AUM Rs Cr at 31-Mar-2026; column F = % mix. The consolidated total (Rs 509,975 Cr) = BFL standalone Rs 372,986 Cr + Bajaj Housing Finance Rs 140,706 Cr less inter-company. Fastest-growing lines FY26: Gold Loans +115% (target Rs 29-31k Cr FY27), CV & Tractor +136%, MFI +75%; 2W/3W deliberately run down (captive -60%). BFL standalone AUM mix (Q4FY26): Urban : Rural : SME : Commercial : Mortgage = 41 : 15 : 19 : 16 : 9. This section is memo only - the P&L / BS are driven off the blended yield and cost-of-funds builds below.')

section(ws, 28, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 29, 'Average Net Advances (Rs Cr)')
label(ws, 30, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 31, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 32, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 33, 'Memo: Model / Audited ratio (%)')
yld = [0.1931, 0.1882, 0.1827, 0.1810, 0.1795, 0.1790, 0.1790]   # C..I
for c, v in zip(['C', 'D', 'E'] + FCST, yld):
    put(ws, f'{c}30', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}29', f'=AVERAGE(BS!{p}18,BS!{c}18)', 'formula')
    put(ws, f'{c}31', f'={c}30*{c}29', 'formula', bold=True)
    put(ws, f'{c}32', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}33', f'=IFERROR({c}31/{c}32,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 35, 'The blended yield on AVERAGE net advances is calibrated so yield x average book reproduces audited Interest Income to ~100% for FY24A-FY26A (row 33 shows the tie). The implied blended yields - 19.3% (FY24A) / 18.8% (FY25A) / 18.3% (FY26A) - are a genuine series: the gentle decline reflects the shift toward secured / lower-yield mortgages, MSME-secured and gold, partly offset by the high-yield consumer / personal-loan core. This single blended yield also carries the small non-loan interest (on the Gsec / liquidity book and bank deposits, ~Rs 2,700 Cr in FY26A - loans are ~90% of interest-earning assets), folded in rather than modelled separately. FY23A / col B blank - no FY22A average base. FY27E-30E held at 18.10% -> 17.90% (management guides NIM moderation of 10-15 bps for FY27, then broadly stable; incremental cost of funds up 30-60 bps but "range-bound"). This Model Interest Income (row 31) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 37, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 38, 'Debt Securities (NCDs + CP) - average balance (Rs Cr)')
label(ws, 39, 'Borrowings other than debt securities (bank + ECB + repo + securitisation) - average balance')
label(ws, 40, 'Deposits - average balance')
label(ws, 41, 'Subordinated (Tier II) - average balance')
label(ws, 42, 'Total Average Borrowings & Deposits (check)', bold=True)
label(ws, 44, 'Cost of Funds - Debt Securities (%)')
label(ws, 45, 'Cost of Funds - Borrowings other than debt securities (%, blended incl. ECB post-hedge)')
label(ws, 46, 'Cost of Funds - Deposits (%)')
label(ws, 47, 'Cost of Funds - Subordinated (%)')
label(ws, 48, 'Lease + Other Interest Expense (Rs Cr, hardcode hist / held flat)')
label(ws, 49, 'Blended Cost of Funds (%, memo, weighted by average balances)')
label(ws, 51, 'Interest Expense - Debt Securities (Rs Cr)')
label(ws, 52, 'Interest Expense - Borrowings other than debt securities (Rs Cr)')
label(ws, 53, 'Interest Expense - Deposits (Rs Cr)')
label(ws, 54, 'Interest Expense - Subordinated (Rs Cr)')
label(ws, 55, 'Total Interest Expense by Instrument + Lease/Other (Rs Cr)', bold=True)
label(ws, 56, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 57, 'Memo: Model / Audited ratio (%)')
# instrument balances: reference BS. Debt sec / borr-other / subordinated are inside BS row 11;
# split by FY26A mix and hold that mix. Deposits = BS row 12.
mix_ds = [0.9797/1, 0, 0, 0]  # placeholder overwritten below
# FY26A instrument split of BS row 11 (Rs 136,332.39): debt sec 133,527.08 -> 0.9794; borr-other 118,000.45 is NOT in row11
# NOTE row 11 = debt sec + borr-other + subordinated = 133,527.08 + 118,000.45 + 2,805.31 = 254,332.84 ... recompute
# (hist_bor above set to 69300.14/91173.99/114114.42/136332.39 which is debt sec + subordinated only? re-derive here)
# We instead reference explicit historical instrument balances:
ds_bal = [65669.85, 87596.09, 111010.88, 133527.08]
bo_bal = [None, None, None, None]  # borrowings-other lives outside; see note
# --- correction: BS row 11 in this model = Debt Securities + Borrowings-other + Subordinated.
#     Provide explicit per-instrument historical balances here and, for forecast, split BS row 11 by held mix.
ds_hist = [65669.85, 87596.09, 111010.88, 133527.08]
bo_hist = [47894.70, 69238.00, 89737.66, 118000.45]
sub_hist = [3630.29, 3577.90, 3103.54, 2805.31]
for c, v in zip(HIST, ds_hist):  put(ws, f'{c}38', v, numfmt=NUMFMT0)
for c, v in zip(HIST, bo_hist):  put(ws, f'{c}39', v, numfmt=NUMFMT0)
for c, v in zip(HIST, [d for d in [44489.79,59966.66,71365.52,68485.55]]): put(ws, f'{c}40', v, numfmt=NUMFMT0)
for c, v in zip(HIST, sub_hist): put(ws, f'{c}41', v, numfmt=NUMFMT0)
# historical: convert period-end to average for C,D,E via AVERAGE(prev,cur); col B keep period-end (no FY22 base)
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}38', f'=AVERAGE({p}38,{c}38)', 'formula', numfmt=NUMFMT0)
# (the above would overwrite the hardcode chain incorrectly) -> instead keep period-end hardcodes on B..E
# Re-set clean: period-end hardcodes on B..E, averages computed only for the expense math via AVERAGE refs to BS.
for c, v in zip(HIST, ds_hist):  put(ws, f'{c}38', v, numfmt=NUMFMT0)
for c, v in zip(HIST, bo_hist):  put(ws, f'{c}39', v, numfmt=NUMFMT0)
for c, v in zip(HIST, [44489.79,59966.66,71365.52,68485.55]): put(ws, f'{c}40', v, numfmt=NUMFMT0)
for c, v in zip(HIST, sub_hist): put(ws, f'{c}41', v, numfmt=NUMFMT0)
# FY26A held mix of (debt sec + borr-other + subordinated) = BS row 11
tot11_26 = 133527.08 + 118000.45 + 2805.31
mix_ds26 = 133527.08 / tot11_26
mix_bo26 = 118000.45 / tot11_26
mix_sub26 = 2805.31 / tot11_26
for c in FCST:
    put(ws, f'{c}38', f'={mix_ds26:.5f}*BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}39', f'={mix_bo26:.5f}*BS!{c}11', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}40', f'=+BS!{c}12', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}41', f'={mix_sub26:.5f}*BS!{c}11', 'formula', numfmt=NUMFMT0)
lease_oth = [None, 120.0, 116.0, 129.9]
for c, v in zip(HIST, lease_oth):
    if v is not None: put(ws, f'{c}48', v)
for c in FCST:
    put(ws, f'{c}48', '=E48', 'formula')
cof_ds  = [None, 0.0770, 0.0800, 0.0770, 0.0765, 0.0760, 0.0760, 0.0758]   # B,C,D,E,F,G,H,I  (B blank - no FY22 base)
cof_bo  = [None, 0.0625, 0.0620, 0.0600, 0.0605, 0.0600, 0.0595, 0.0595]
cof_dp  = [None, 0.0730, 0.0770, 0.0785, 0.0780, 0.0775, 0.0770, 0.0768]
cof_sub = [None, 0.0830, 0.0870, 0.0830, 0.0830, 0.0830, 0.0830, 0.0830]
for c, v in zip(HIST + FCST, cof_ds):
    if v is not None: put(ws, f'{c}44', v, numfmt=PCTFMT)
for c, v in zip(HIST + FCST, cof_bo):
    if v is not None: put(ws, f'{c}45', v, numfmt=PCTFMT)
for c, v in zip(HIST + FCST, cof_dp):
    if v is not None: put(ws, f'{c}46', v, numfmt=PCTFMT)
for c, v in zip(HIST + FCST, cof_sub):
    if v is not None: put(ws, f'{c}47', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}42', f'=AVERAGE(BS!{p}13,BS!{c}13)', 'formula', bold=True)
    put(ws, f'{c}49', f'=IFERROR({c}55/{c}42,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}51', f'={c}44*AVERAGE({p}38,{c}38)', 'formula')
    put(ws, f'{c}52', f'={c}45*AVERAGE({p}39,{c}39)', 'formula')
    put(ws, f'{c}53', f'={c}46*AVERAGE({p}40,{c}40)', 'formula')
    put(ws, f'{c}54', f'={c}47*AVERAGE({p}41,{c}41)', 'formula')
    put(ws, f'{c}55', f'=SUM({c}51:{c}54)+{c}48', 'formula', bold=True)
    put(ws, f'{c}56', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}57', f'=IFERROR({c}55/{c}56,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 59, 'Bajaj Finance discloses interest expense by instrument in total (AR26 p.321) but not a per-instrument RATE. Rates (rows 44-47) are MODELLED - calibrated so rate x AVERAGE(prior, current) instrument balance + lease/other (row 48) reproduces audited Finance Costs: FY24A-26A model/audited ~99-101% (row 57 shows the tie). FY26A per-instrument implied rates: Debt Securities ~7.7-7.8% (listed NCDs mostly 7.2-8.1% coupons + CP ~6.6-7.8%); Borrowings-other ~6.0-6.2% BLENDED (bank term loans ~7.5-8%, but pulled down by cheap TREPs / repo at ~6% and by the fully-hedged ECB at ~7.2-8.1% post-hedge / 4.6-4.9% contracted); Deposits ~7.9-8.0% (retail FD the most expensive marginal money); Subordinated Tier-II ~8.3% (legacy 8.05-8.94% coupons). Blended CoF ~7.15-7.2% (Q4FY26 standalone reported 7.47%; the reported figure is on a slightly different base). FY23A / col B left blank (no FY22A average base). FY27E-30E: rates held broadly flat, +5 bp on Debt Securities in FY27 then easing (management: incremental CoF up 30-60 bps but "range-bound, slight upward bias"); blended CoF ~7.2% -> ~7.15%. This Total (row 55) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode. Forecast instrument split holds the FY26A mix of BS row 11 (Debt Securities 52.5% / Borrowings-other 46.4% / Subordinated 1.1%).')

section(ws, 61, '4. Company-Disclosed Operating Parameters (%, reference only)')
label(ws, 62, 'Net Interest Margin - NII / avg AUF (standalone, PPT basis)')
label(ws, 63, 'Cost of Funds (standalone, company-reported quarterly, %)')
label(ws, 64, 'Opex to Net Total Income (standalone, %)')
label(ws, 65, 'Loan Loss to Average AUF (standalone, %)')
label(ws, 66, 'Return on Average AUF (standalone, %)')
label(ws, 67, 'Return on Average Equity (standalone, %)')
co_nim = [None, None, 0.1180, 0.1195]
co_cof = [None, None, 0.0790, 0.0747]
co_cti = [None, None, 0.3480, 0.3430]
co_llp = [None, None, 0.0275, 0.0254]
co_roa = [None, None, 0.0527, 0.0534]
co_roe = [None, None, 0.2090, 0.1860]
for c, arr in zip(range(62, 68), [co_nim, co_cof, co_cti, co_llp, co_roa, co_roe]):
    for cc, v in zip(HIST, arr):
        if v is not None: put(ws, f'{cc}{c}', v, numfmt=PCTFMT)
note(ws, 69, 'Source: Q4FY26 PPT p.47-48 and 19-year snapshot p.36 (standalone "before one-time actions & presentation change" where relevant). Bajaj Finance quotes ROA / loan-loss / opex ratios on AVERAGE ASSETS UNDER FINANCE (AUF), a slightly narrower base than this model\'s average total assets, so the model\'s Du Pont ROAA (~5.0-5.3%) sits just below the company\'s ~5.3% standalone ROA. Both are shown, flagged as distinct definitions. Consolidated ROA is lower (~4.3-4.6%) because Bajaj Housing Finance (~2.3% ROA) dilutes the group.')

section(ws, 71, '5. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 72, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 73, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings & Deposits)')
label(ws, 74, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}72', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}18,BS!{c}18),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}13,BS!{c}13),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'={c}72-{c}73', 'formula', numfmt=PCTFMT)

section(ws, 76, '6. Subsidiary Snapshot (memo - consolidated group, FY26A; Rs Cr)')
label(ws, 77, 'Bajaj Housing Finance Ltd (BHFL, 86.70%) - listed HFC')
label(ws, 78, 'Bajaj Financial Securities Ltd (BFinsec, 100%) - broking / MTF')
label(ws, 79, 'Bajaj Finserv Direct Ltd (associate, 19.9%) - digital marketplace')
subs = {77: 'AUM Rs 140,706 Cr (+23%) ; PAT Rs 2,560 Cr (+18%) ; ROE 12.1% ; GNPA 0.27% ; CRAR 22.46%',
        78: 'AUM Rs 7,984 Cr (+77%) ; PAT Rs 203 Cr (+46%) ; ROE 12.0% ; MTF book Rs 6,783 Cr',
        79: 'Associate (equity-method); digital financial-products marketplace (Bajaj Markets)'}
for r, v in subs.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 30
note(ws, 81, 'Bajaj Finance STANDALONE is the model. The consolidated group adds Bajaj Housing Finance (Rs 1.41 lakh Cr AUM - ~28% of group AUM but a very different low-yield / low-credit-cost / ~2.3% ROA mortgage profile) and Bajaj Financial Securities. Consolidated is a MEMO only (Executive Summary + Ratios tabs). A likely FY27-28 event - BFL selling BHFL down from 86.70% to the 75% minimum public shareholding floor - would generate another exceptional book gain and raise non-controlling interest; it is NOT modelled.')

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}31", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}55", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}76)', 'formula')
    put(ws, f'{c}15', f'={p}15*(1+{c}77)', 'formula')
    put(ws, f'{c}17', f'={c}78*BS!{p}23', 'formula')
    put(ws, f'{c}26', f'={c}79*BS!{p}23', 'formula')
    put(ws, f'{c}29', f'={c}80*BS!{p}20', 'formula')
    put(ws, f'{c}27', f"={c}81*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}28', f'={c}82*{c}22-{c}26-{c}27-{c}29', 'formula')
    put(ws, f'{c}38', f"={c}83*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}44', 0, 'formula')
    put(ws, f'{c}49', f'={c}84*{c}45', 'formula')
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
label(ws, 11, 'Stage 3 Gross Advances (Rs Cr) = GNPA (Ind-AS)')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}18', 'formula')
    put(ws, f'{c}8', f'=1-{c}7-{c}6', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}9', f'={c}8*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}7*{c}5', 'formula')
    put(ws, f'{c}11', f'={c}6*{c}5', 'formula')
s3 = [0.0119, 0.0105, 0.0118, 0.0127, 0.0124, 0.0120, 0.0118, 0.0115]
s2 = [0.0146, 0.0150, 0.0164, 0.0114, 0.0115, 0.0112, 0.0110, 0.0110]
for c, v in zip(ALLC, s3): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, s2): put(ws, f'{c}7', v, numfmt=PCTFMT)
note(ws, 12, 'Stage % anchored to the audited Note-9 stage-wise gross carrying amounts, FY23A-FY26A [AR24 p.263; AR26 p.295]: Stage 3 gross Rs 2,175 / 2,600 / 3,678 / 4,789 Cr; Stage 2 gross Rs 2,673 / 3,721 / 5,083 / 4,313 Cr; total gross carrying Rs 182,938 / 247,853 / 310,762 / 376,792 Cr. Model base (row 5) = BS Net Advances (per reference-model convention), so absolute Rs figures run ~2% below the audited gross carrying amount; GNPA / NNPA / PCR PERCENTAGES come out right. Company-reported (Ind-AS Stage 3) Gross NPA %: FY23A 1.19% / FY24A 1.05% / FY25A 1.18% / FY26A 1.27%; Net NPA % 0.43 / 0.46 / 0.56 / 0.52%. FY27E-30E: Stage 3 modelled to ease gently 1.27% -> 1.15% as the FY26 MSME risk-pruning seasons out and the Q3FY26 accelerated-ECL overlay (Rs 1,406 Cr) unwinds; Stage 2 normalises to ~1.10-1.15%. Consolidated GNPA (1.01% FY26) is far lower - Bajaj Housing Finance (Rs 1.4 lakh Cr, GNPA 0.27%) dilutes the group.')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
cov1 = [0.0090, 0.0080, 0.0092, 0.0127]
cov2 = [0.3198, 0.3016, 0.3300, 0.4691]
cov3 = [0.6382, 0.5646, 0.5322, 0.5971]
for c, v in zip(HIST, cov1): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov2): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov3): put(ws, f'{c}17', v, numfmt=PCTFMT)
fcov1 = [0.0120, 0.0115, 0.0112, 0.0110]
fcov2 = [0.4400, 0.4200, 0.4100, 0.4000]
fcov3 = [0.6000, 0.6000, 0.6000, 0.6000]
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
note(ws, 24, 'Coverage ratios from the audited Note-9 ECL allowance by stage [AR24 p.263; AR26 p.295]: total ECL Rs 3,841 / 4,518 / 6,402 / 9,566 Cr FY23A-26A; Stage 3 coverage (PCR) 63.8% / 56.5% / 53.2% / 59.7% (company-quoted "PCR on stage 3" 54% Mar-25 -> 60% Mar-26 - ties). Stage 1+2 ("standard-asset") coverage rose sharply into FY26A on the Rs 1,406 Cr Q3 accelerated-ECL overlay + Rs 142 Cr Q4 macro overlay (company: stage 1&2 coverage 180 bps Mar-26 vs ~120 bps a year earlier). FY27E-30E: PCR held at the ~60% management-target level; Stage 1 / Stage 2 coverage eased back toward ~1.1% / ~42% as the overlays are absorbed. Applied to the model base (BS Net Advances) the bottom-up Total ECL reproduces the audited figure to within ~1-2%.')

section(ws, 26, '3. Gross & Net NPA (Ind-AS Stage 3 basis)')
label(ws, 27, 'GNPA (Rs Cr)')
label(ws, 28, 'NNPA (Rs Cr) = GNPA - Stage 3 ECL')
label(ws, 29, 'GNPA (%, of Gross Advances)')
label(ws, 30, 'NNPA (%, of Gross Advances less Stage 3 ECL)')
label(ws, 31, 'Provision Coverage Ratio, PCR (%) = Stage 3 ECL / GNPA (management definition)')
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
    put(ws, f'{c}34', 3936.84 if c == 'B' else f'={p}22', 'input' if c == 'B' else 'formula')
    put(ws, f'{c}35', f'={c}22', 'formula')
    put(ws, f'{c}36', f'=+PL!{c}38', 'formula')
    put(ws, f'{c}37', f'=({c}35-{c}34)-{c}36', 'check', numfmt=NUMFMT0)
note(ws, 38, 'The gap (row 37) is EXPECTED, not an error - PL Impairment is the actual audited full-year charge (which for Bajaj Finance is dominated by write-offs: Rs 3,327 / 4,136 / 7,041 / 9,126 Cr FY23A-26A, ~2.5-3% of loans), while (Closing - Opening ECL) is only the loan-ECL STOCK movement. Bajaj Finance runs an "accelerated write-off" policy on unsecured consumer / PL exposures, so the ECL stock stays modest relative to the flow. FY23A opening ECL is the audited FY22-end figure (Rs 3,936.84 Cr). Kept as an independent cross-check only.')

section(ws, 40, '5. Credit Cost')
label(ws, 41, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}41', f'=IFERROR({c}36/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 43, '6. Memo: One-Time ECL Actions, Write-offs & Provisions Split')
label(ws, 44, 'Q3FY26 accelerated ECL overlay (balance-sheet resilience) (Rs Cr)')
label(ws, 45, 'Q4FY26 additional management / macro-economic overlay (Rs Cr)')
label(ws, 46, 'Q1FY27 prudent management / macro-economic provision (Rs Cr)')
label(ws, 47, 'Bad Debts Written Off (Rs Cr)')
label(ws, 48, 'Write-off (%, of Gross Advances)')
label(ws, 49, 'Provision for NPA / Stage-3 charge (P&L, RBI break-up) (Rs Cr)')
label(ws, 50, 'Provision for Standard Assets / Stage-1&2 charge (P&L, RBI break-up) (Rs Cr)')
put(ws, 'E44', 1406.0, numfmt=NUMFMT0)
put(ws, 'E45', 142.0, numfmt=NUMFMT0)
put(ws, 'F46', 296.0, numfmt=NUMFMT0)
wo = [3326.59, 4135.75, 7041.22, 9126.12]
for c, v in zip(HIST, wo): put(ws, f'{c}47', v)
for c in ALLC:
    put(ws, f'{c}48', f'=IFERROR({c}47/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
put(ws, 'D49', 489.05, numfmt=NUMFMT0); put(ws, 'E49', 901.97, numfmt=NUMFMT0)
put(ws, 'D50', 1395.21, numfmt=NUMFMT0); put(ws, 'E50', 2261.83, numfmt=NUMFMT0)
note(ws, 51, 'One-time ECL actions [Q4FY26 PPT p.22; Q1FY27 PPT p.8]: Q3FY26 Rs 1,406 Cr accelerated ECL to "enhance balance-sheet resilience"; Q4FY26 Rs 142 Cr additional macro overlay; Q1FY27 Rs 296 Cr prudent management / macro provision (geopolitical + monsoon). Write-offs run ~2.5-3% of loans - the real loss engine for an unsecured-heavy consumer lender. RBI "Provisions & Contingencies" break-up [AR26 p.374]: stage-3 (NPA) provision charge Rs 489 Cr (FY25) -> Rs 902 Cr (FY26); standard-asset (stage 1+2) provision Rs 1,395 Cr -> Rs 2,262 Cr. RBI raised the consumer-credit risk weight from 100% to 125% in Nov-2023 (a capital, not provision, action - see Capital Adequacy tab).')

section(ws, 53, '7. Q1FY27A Reference (quarter ended 30-Jun-2026, standalone)')
label(ws, 54, 'Gross NPA / Stage 3 (%)')
label(ws, 55, 'Net NPA / Net Stage 3 (%)')
label(ws, 56, 'Provision Coverage Ratio / PCR (%)')
label(ws, 57, 'Stage 1 & 2 coverage (bps)')
put(ws, 'B54', 0.0120, numfmt=PCTFMT); put(ws, 'B55', 0.0049, numfmt=PCTFMT)
put(ws, 'B56', 0.60); put(ws, 'B57', 0.0187, numfmt=PCTFMT)
note(ws, 58, 'Reference only [Q1FY27 PPT p.33]. Standalone GNPA 1.20% (Mar-26 1.27%), NNPA 0.49% (Mar-26 0.52%), PCR 60%, stage-1&2 coverage 187 bps. Loan loss / avg AUF 2.07% in Q1FY27 (1.31% ex the Rs 296 Cr overlay), down from 2.47% in Q1FY26. Management "optimistic about the credit cost outlook for FY27", contingent on no material adverse geopolitical effects. Not naively extrapolated across the forecast.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI Scale-Based Regulation, NBFC - Upper Layer)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (Tier I estimated as Net Worth less intangibles & DTA; ratios are the audited disclosure)')
label(ws, 5, 'Tier I Capital / CET1 (Rs Cr, model estimate)')
label(ws, 6, 'Tier II Capital (Rs Cr, model estimate)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [49914.25, 70219.11, 85895.97, 100590.78]
hist_t2 = [3808.12, 3297.13, 3421.19, 4282.53]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
label(ws, 9, 'Modelled Annual Tier II Increment / (Run-off) (Rs Cr)')
t2_inc = [-200, -200, -200, -200]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}9', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}54-PL!{c}66', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}9', 'formula')
note(ws, 11, 'Bajaj Finance publishes only the CRAR / Tier I / Tier II RATIOS, not the absolute regulatory capital. Tier I capital here is ESTIMATED as Net Worth less intangible assets, intangibles under development and the deferred-tax asset (Rs 49,914 / 70,219 / 85,896 / 100,591 Cr FY23A-26A); Tier II is then backed out from the published Tier II % x implied RWA (Rs 3,808 / 3,297 / 3,421 / 4,283 Cr - mostly the standard-asset ECL element plus the discounted value of the amortising Tier-II NCDs, which had fallen to just Rs 120 Cr of eligible value by FY26A). FY27E-30E: Tier I rolls forward as prior + PAT - Dividend (no fresh equity raised FY23-FY26); Tier II modelled with a Rs 200 Cr/yr run-off as the old sub-debt rolls out of eligibility.')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [215148.0, 326448.7, 407283.2, 486651.1]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}23', 'formula')
for c, v in zip(HIST, hist_rwa): put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [1.13, 1.13, 1.13, 1.13]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt=XRAT)
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'Historical RWA is derived so that the published Tier I % (23.20 / 21.51 / 21.09 / 20.67%) and CRAR (24.97 / 22.52 / 21.93 / 21.55%) reproduce off the estimated capital base. The implied RWA / Total Assets ran ~1.00x (FY23A) rising to ~1.13x (FY26A) - ABOVE 1.0x because RBI raised the risk weight on consumer-credit exposure from 100% to 125% (notification 16-Nov-2023, effective FY24), and a large share of the Bajaj Finance book is exactly that. FY27E-30E holds ~1.13x (a small further mix shift toward secured mortgages / MSME-secured / gold would pull it down, but that is left as upside).')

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
rep_crar = [0.2497, 0.2252, 0.2193, 0.2155]
for c, v in zip(HIST, rep_crar): put(ws, f'{c}25', v, numfmt=PCTFMT)
note(ws, 26, 'Historical CRAR (24.97% / 22.52% / 21.93% / 21.55% FY23A-26A - row 25) is the audited disclosure [AR24 p.330; AR26 p.368]; the modelled roll-forward (row 23) reproduces it by construction. The steep FY23A->FY24A drop is the Nov-2023 consumer-credit risk-weight hike (100% -> 125%); the gentle drift since is RWA compounding at ~20-25%/yr against Tier I that grows only on retained profit (no equity raise, payout ~13-16%). Model CRAR drifts to ~20-21% across the forecast - still well above the RBI 15% NBFC-UL minimum. Q1FY27A standalone CRAR 20.90% (Tier I 20.01%). Management (Q1FY27 call): the first capital lever is diluting Bajaj Housing Finance from 86.7% to the 75% MPS floor; a fresh BFL equity raise only if growth keeps accelerating after that.')

section(ws, 28, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 29, 'CRAR - standalone (%)')
label(ws, 30, 'Tier I - standalone (%)')
label(ws, 31, 'Leverage - standalone (x, Total Assets / Net Worth approx.)')
label(ws, 32, 'CRAR - consolidated (%)')
put(ws, 'B29', 0.2090, numfmt=PCTFMT); put(ws, 'B30', 0.2001, numfmt=PCTFMT)
put(ws, 'B31', 4.3, numfmt=XRAT); put(ws, 'B32', 0.2090, numfmt=PCTFMT)
note(ws, 33, 'Reference only [Q1FY27 PPT p.31, p.43]. Standalone leverage ~4.3x (consolidated ~4.9x). Consolidated CRAR 21.55% (Q4FY26) -> 20.90% (Q1FY27); Bajaj Housing Finance standalone CRAR 22.46% (FY26) / 21.59% (Q1FY27).')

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
label(ws, 6, 'AUM-vs-BS gap (assignment / securitisation pool + principal-vs-carrying) (Rs Cr)')
label(ws, 7, 'Standalone AUM', bold=True)
label(ws, 8, 'Average Standalone AUM (Rs Cr)')
label(ws, 9, 'AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 367225.96)
put(ws, 'B6', 5760.04)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.20, 0.18, 0.15, 0.12]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}18', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5/B6 (FY26A): On-Book Net Advances Rs 367,226 Cr (BS Loans); the Rs 5,760 Cr "gap" reconciles to Bajaj Finance\'s disclosed STANDALONE AUM of Rs 372,986 Cr [Q4FY26 PPT p.47] - it is off-book assigned / securitised pools (securitisation carrying value Rs 7,733 Cr at Mar-26, of which associated liability Rs 6,694 Cr is on-book) plus principal-vs-Ind-AS-carrying differences. FY27E-30E: on-book from the BS build; the gap grown ~12-20%/yr (Bajaj Finance has stepped up securitisation - the pool more than tripled in FY26). This row 7 feeds Segment Profile row 5.')

section(ws, 13, '2. Franchise & Volume Metrics (standalone / group as disclosed)')
label(ws, 14, 'New Loans Booked (MM) - consolidated')
label(ws, 15, 'Customer Franchise (MM, period-end) - consolidated')
label(ws, 16, 'New Customers Added (MM) - consolidated')
label(ws, 17, 'Geographic Presence (locations)')
label(ws, 18, 'Gold Loan Branches')
newloans = [52.45, 61.0, 68.0, 74.0, 80.0]
custfr   = [119.33, 138.0, 157.0, 176.0, 194.0]
newcust  = [17.51, 19.0, 19.0, 19.0, 18.0]
geo      = [4098, 4250, 4400, 4550, 4700]
gold_br  = [1507, 2750, 3300, 3600, 3800]
for c, v in zip(DA_ALL, newloans): put(ws, f'{c}14', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, custfr):   put(ws, f'{c}15', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, newcust):  put(ws, f'{c}16', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, geo):      put(ws, f'{c}17', v, numfmt=NUMFMT0)
for c, v in zip(DA_ALL, gold_br):  put(ws, f'{c}18', v, numfmt=NUMFMT0)
note(ws, 19, 'FY26A actuals [Q4FY26 PPT p.7, p.21, p.62]: 52.45 MM new loans (+21%), 17.51 MM new customers, franchise 119.33 MM, 4,098 locations, 1,507 gold-loan branches. FY27 GUIDANCE [Q1FY27 PPT p.7]: 60-62 MM new loans, 18-20 MM new customers, 150-175 new locations, gold-loan branches to 2,700-2,800, MFI branches to 520-550. FY28E-30E extrapolated. These are volume / reach memos - the P&L / BS are driven off the balance-sheet build, not off loan counts.')

section(ws, 21, '3. Memo: Annual History (Rs Cr)')
ws['B22'] = 'FY22A'; ws['C22'] = 'FY23A'; ws['D22'] = 'FY24A'; ws['E22'] = 'FY25A'; ws['F22'] = 'FY26A'
for cc in ['B22', 'C22', 'D22', 'E22', 'F22']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 23, 'Standalone AUM (Rs Cr)')
label(ws, 24, 'Consolidated Group AUM (Rs Cr)')
label(ws, 25, 'Bajaj Housing Finance AUM (Rs Cr)')
label(ws, 26, 'Consolidated PAT (reported, Rs Cr)')
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [150000, 181800, 246900, 308832, 372986]): put(ws, f'{cc}23', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [197454, 247379, 330615, 416661, 509975]): put(ws, f'{cc}24', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [53322, 69228, 91370, 114684, 140706]): put(ws, f'{cc}25', v, numfmt=NUMFMT0)
for cc, v in zip(['B', 'C', 'D', 'E', 'F'], [7028, 11508, 14451, 16779, 19332]): put(ws, f'{cc}26', v, numfmt=NUMFMT0)
note(ws, 27, 'Consolidated group AUM 3-yr CAGR (FY23A-26A) ~27%; FY26 +22% to Rs 509,975 Cr (crossed Rs 5 lakh Cr). Bajaj Housing Finance grew from ~26% of group AUM (FY23) to ~28% (FY26). Standalone FY24A / FY25A both shown at ~Rs 308,832 Cr because the Q4FY26 deck restates the FY25 comparative on a like-for-like basis; the FY24 Annual Report AUM was ~Rs 310,968 Cr. Sources: [Q4FY26 PPT p.36, p.64; AR24 / AR26]. FY22A figures approximate (19-year snapshot deck-chart reads).')

section(ws, 29, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 30, 'Standalone AUM (Rs Cr)')
label(ws, 31, 'Consolidated Group AUM (Rs Cr)')
label(ws, 32, 'Bajaj Housing Finance AUM (Rs Cr)')
put(ws, 'B30', 400388, numfmt=NUMFMT0); put(ws, 'B31', 546944, numfmt=NUMFMT0); put(ws, 'B32', 149624, numfmt=NUMFMT0)
note(ws, 33, 'Q1FY27 standalone AUM Rs 400,388 Cr (+23% YoY); consolidated group AUM Rs 546,944 Cr (+24%); Bajaj Housing Finance AUM Rs 149,624 Cr (+24%). Delivered Rs 36,969 Cr of consolidated AUM growth in the quarter, a record. Management did NOT revise FY27 guidance on the strong Q1 - waiting for Q2 [Q1FY27 PPT p.6-7; earnings-call summary]. Reference only.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F', 'G']
QLAB = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'FY26A']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - BAJAJ FINANCE STANDALONE (Rs Cr) - as company-disclosed')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q1FY26-Q1FY27 investor presentations (BFL standalone "Financial summary" pages). NTI, PPOP and loan-loss lines are post the AR26 presentation change where stated. FY26A = audited full year. Q3FY26 loan losses / PBT are AFTER the Rs 1,406 Cr accelerated-ECL overlay, the Rs 250 Cr New Labour Codes charge and the Rs 1,416 Cr BHFL-share-sale exceptional gain (net exceptional +Rs 1,166 Cr).')

qd = {
 6:  ('Standalone AUM (period-end)', [325438, 338121, 353765, 372986, 400388, 372986]),
 7:  ('Assets Under Finance / BS Loans (period-end)', [320705, 332545, 348138, 367226, 395219, 367226]),
 8:  ('Interest Income', [14491, 14969, 15695, 16203, 17369, 61357]),
 9:  ('Net Interest Income', [9270, 9725, 10231, 10716, 11495, 39940]),
 10: ('Net Total Income (NTI, post presn change)', [11328, 11942, 12605, 12944, 13929, 48437]),
 11: ('Operating Expenses', [3852, 4021, 4264, 4507, 4789, 16641]),
 12: ('Pre-Provisioning Operating Profit', [7476, 7921, 8341, 8437, 9140, 31796]),
 13: ('Loan Losses & Provisions (P&L Impairment)', [1930, 2218, 3569, 1953, 1977, 9290]),
 14: ('Profit Before Tax', [5546, 5703, 5938, 6484, 7163, 23672]),
 15: ('Profit After Tax', [4133, 4251, 4581, 4840, 5346, 17804]),
 16: ('EPS (Rs, not annualised; split/bonus-adjusted)', [6.66, 6.84, 7.37, 7.78, 8.60, 28.65]),
 17: ('Opex to NTI (%)', [0.3400, 0.3370, 0.3380, 0.3380, 0.3440, 0.3430]),
 18: ('Loan Loss to Average AUF (%, annualised)', [0.0247, 0.0272, 0.0254, 0.0231, 0.0207, 0.0254]),
 19: ('Return on Avg AUF (%, annualised)', [0.0530, 0.0521, 0.0540, 0.0525, 0.0560, 0.0534]),
 20: ('Return on Avg Equity (%, annualised)', [0.1840, 0.1837, 0.1925, 0.1876, 0.2020, 0.1860]),
 21: ('GNPA / Gross Stage 3 (%, standalone)', [None, None, None, 0.0127, 0.0120, 0.0127]),
 22: ('NNPA / Net Stage 3 (%, standalone)', [None, None, None, 0.0052, 0.0049, 0.0052]),
 23: ('CRAR (%, standalone)', [None, None, None, 0.2155, 0.2090, 0.2155]),
 25: ('Memo - Consolidated AUM (period-end)', [441450, None, None, 509975, 546944, 509975]),
 26: ('Memo - Consolidated PBT (reported)', [6368, None, None, 7410, 8149, 25817]),
 27: ('Memo - Consolidated PAT (reported)', [4765, None, None, 5553, 6081, 19332]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None: continue
        if r in (17, 18, 19, 20, 21, 22, 23):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        elif r == 16:
            put(ws, f'{c}{r}', v)
        else:
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
ws.column_dimensions['A'].width = 48
note(ws, 29, 'The quarterly shape shows a steady, high-quality compounding machine: standalone PAT rose every quarter (Rs 4,133 -> 5,346 Cr) at ~20% YoY, PPOP margin stable, credit cost improving (loan-loss/AUF 2.47% -> 2.07%). Q3FY26 was the "kitchen-sinking" quarter (Rs 1,406 Cr accelerated ECL) that also booked the FY26 BHFL-sale gain. Standalone CRAR eased 21.55% -> 20.90% over the last two quarters as ~23% RWA growth outpaced retained profit.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'BAJAJ FINANCE LIMITED - RATIO ANALYSIS (STANDALONE)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 950
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). '
            'Per-share data is on the RESTATED Re-1 face value (post the FY26 1:2 split + 4:1 bonus). '
            'CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is preserved automatically across model rebuilds.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Net Total Income', 22), 12: ('Total Operating Expenses (incl. Fees & Comm. Expense)', 30),
         14: ('Impairment (Loan Losses & Provisions)', 38), 15: ('Profit Before Tax', 45),
         16: ('Tax', 51), 17: ('Profit After Tax (PAT)', 54)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
label(ws, 18, 'Total Income (memo)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}19*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}35*10', 'formula')
    put(ws, f'{c}18', f'=+PL!{c}61*10', 'formula')

section(ws, 20, 'Balance Sheet (Rs Mn)')
set_years(ws, 20, ALLC, YALL)
bsmap = {21: ('Equity Capital', 6), 22: ('Reserves & Other Equity', 8), 23: ('Net Worth', 9),
         24: ('Borrowings (wholesale)', 11), 25: ('Deposits', 12), 26: ('Total Borrowings & Deposits', 13),
         27: ('Other Liabilities & Provisions', 14), 28: ('Total Liabilities & Equity', 15),
         29: ('Investments', 19), 30: ('Advances (Net)', 18), 31: ('Fixed Assets', 20),
         32: ('Other Assets', 21), 33: ('Cash & Bank Balances', 22), 34: ('Total Assets', 23)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (23, 28, 34)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (23, 28, 34)))

section(ws, 36, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 36, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 30, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 30}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 49, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 49, ALLC, YALL)
for r in [23, 24, 25, 26, 30, 34]:
    put(ws, f'A{r + 27}', ws[f'A{r}'].value); ws[f'A{r + 27}'].font = f_formula()
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 27}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 63, 'Asset Quality')
set_years(ws, 63, ALLC, YALL)
label(ws, 64, 'Gross NPA / Stage 3 (%)')
label(ws, 65, 'Net NPA / Stage 3 (%)')
label(ws, 66, 'Provision Coverage Ratio, PCR (%)')
label(ws, 67, 'Total ECL Provision (Rs Mn)')
label(ws, 68, 'Credit Cost (%, of avg Gross Advances)')
label(ws, 69, 'Bad-Debt Write-off (%, of Gross Advances)')
for c in ALLC:
    put(ws, f'{c}64', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Asset Quality'!{c}22*10", 'formula')
    put(ws, f'{c}68', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}69', f"=+'Asset Quality'!{c}48", 'formula', numfmt=PCTFMT)

section(ws, 71, 'Yields / Costs / Margins')
set_years(ws, 71, ALLC, YALL)
label(ws, 72, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 73, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings & Deposits)')
label(ws, 74, 'Spread (%) = Yield - Cost of Funds')
label(ws, 75, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 76, 'NIM (%) = NII / Average Total Assets')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}72', f"=+'Segment Profile'!{c}72", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f"=+'Segment Profile'!{c}73", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'={c}72-{c}73', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IFERROR({c}9/(AVERAGE(BS!{p}25,BS!{c}25)*10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}76', f'=IFERROR({c}9/(AVERAGE(BS!{p}23,BS!{c}23)*10),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 78, 'Other Operating Indicators')
set_years(ws, 78, ALLC, YALL)
label(ws, 79, 'Opex to Net Total Income (%, model = Total Opex / NTI)')
label(ws, 80, 'Interest Income / Total Income (%)')
label(ws, 81, 'Non-Interest & Other Income / Total Income (%)')
label(ws, 82, 'Debt-Equity Ratio (x) = Total Borrowings & Deposits / Net Worth')
label(ws, 83, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}79', f"=+PL!{c}32", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}80', f'={c}7/{c}18', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f'={c}10/{c}18', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f'={c}26/{c}23', 'formula', numfmt=XRAT)
    put(ws, f'{c}83', f'={c}34/{c}23', 'formula', numfmt=XRAT)

section(ws, 85, 'Capital Adequacy')
set_years(ws, 85, ALLC, YALL)
label(ws, 86, 'CRAR (%)')
label(ws, 87, 'Tier I (%)')
label(ws, 88, 'RWA / Total Assets (x)')
for c in ALLC:
    put(ws, f'{c}86', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}87', f"=+'Capital Adequacy'!{c}21", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}88', f"=+'Capital Adequacy'!{c}17", 'formula', numfmt=XRAT)

section(ws, 91, 'Valuation Table')
set_years(ws, 91, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 92), ('Shares in Issue (Mn, restated Re 1)', 93), ('EPS (Rs)', 94),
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
        put(ws, f'{c}101', f'={c}17/{c}34', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}102', f'={c}17/{c}23', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}101', f'={c}17/AVERAGE({p}34,{c}34)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}102', f'={c}17/AVERAGE({p}23,{c}23)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}103', f'=+PL!{c}68', 'formula')
    put(ws, f'{c}104', f'=IF(ISNUMBER($B$3),{c}103/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 105, 'CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for PE / P-BV / P-ABV / Dividend-Yield to populate. FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods. All per-share figures are on the restated Re-1 face value. NOTE FY25A/FY26A PAT (and hence EPS / ROE) include the exceptional BHFL-share-sale gains (Rs 2,544 Cr / Rs 1,416 Cr); on a clean pre-exceptional basis FY26A PAT is ~Rs 16,900 Cr and ROE ~18%. The forecast carries no exceptional items.')

section(ws, 107, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 107, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 108), ('Less: Cost of Funds (Finance Costs)', 109),
               ('Net Interest Margin', 110), ('Add: Non-Interest & Other Income', 111),
               ('Less: Operating Expenses', 112), ('Less: Impairment / Credit Cost', 113),
               ('Add: Exceptional Items', 114), ('PBT Margin', 115), ('Less: Tax', 116),
               ('ROAA', 117), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 118),
               ('ROAE (%) = ROAA x Leverage', 119)]:
    label(ws, r, lab, bold=(r == 119))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}34,{c}34)' if c != 'B' else f'{c}34'
    basenw = f'AVERAGE({p}23,{c}23)' if c != 'B' else f'{c}23'
    put(ws, f'{c}108', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}109', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}110', f'={c}108-{c}109', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}111', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}112', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}113', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}114', f'=(PL!{c}44*10)/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}115', f'={c}110+{c}111-{c}112-{c}113+{c}114', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}116', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}117', f'={c}115-{c}116', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}118', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}119', f'={c}117*{c}118', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 121, 'All Du Pont lines are on AVERAGE TOTAL ASSETS. This model\'s ROAA (row 117, ~5.0-5.3%) sits just below Bajaj Finance\'s company-reported standalone "Return on Average AUF" (Segment Profile Section 4: 5.27% FY25A / 5.34% FY26A) because the company quotes ROA on the narrower Assets-Under-Finance base. ROAE (row 119) ties closely to the Valuation-Table ROAE (row 102). Consolidated ROA/ROE (Executive Summary) run lower (~4.3-4.6% / ~18-19%) because Bajaj Housing Finance (~2.3% ROA) dilutes the group.')

section(ws, 123, 'Reference - Management Guidance (Q4FY26 & Q1FY27 PPT + Q1FY27 Earnings Call, 30-Jul-2026)')
label(ws, 124, 'Long-term corridor (consolidated)')
label(ws, 125, 'AUM / Volume (FY27)')
label(ws, 126, 'NIM / Margins (FY27)')
label(ws, 127, 'Opex (FY27)')
label(ws, 128, 'Credit Cost (FY27)')
label(ws, 129, 'Capital')
ref = {124: 'AUM growth 23-25% | Profit growth 23-24% | ROA 4.3-4.7% | ROE 19-21% | GNPA <1.4% | NNPA <0.5%.',
       125: 'FY27 not revised on the strong Q1 (wait for Q2). New loans 60-62 MM; new customers 18-20 MM; 150-175 new locations; gold-loan branches to 2,700-2,800 (gold AUM target Rs 29-31k Cr).',
       126: 'Expect 10-15 bps NIM moderation for FY27 (re-evaluate after Q2). Incremental cost of funds up 30-60 bps but "range-bound, slight upward bias".',
       127: 'Confident of 25-40 bps improvement in Opex-to-NTI in FY27 (New Labour Codes added ~10 bps / Rs 60 Cr in Q1FY27). FINAI: AI unit 230 -> 400, digital-platforms +300.',
       128: '"Optimistic about the credit cost outlook for FY27", contingent on no material adverse geopolitical effects. Q1FY27 carried a prudent Rs 296 Cr management / macro overlay.',
       129: 'Consolidated leverage 4.9x. First lever: dilute Bajaj Housing Finance from 86.7% to the 75% MPS floor. A fresh BFL equity raise only if growth keeps accelerating after that.'}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 32
note(ws, 131, 'Bajaj Finance holds quarterly earnings calls and gives a LONG-TERM corridor (not point) guidance. The FY27E-30E drivers in this model are calibrated to that corridor and to Bajaj Finance\'s own FY24A-26A ratio history; each is flagged as a modelled judgement on its own tab. This model\'s FY27E output (see Executive Summary): standalone net-advances growth ~24%, blended yield ~18.1%, credit cost ~2.3%, Opex/NTI ~34%, ROA (on avg total assets) ~5.0%, ROE ~19-20%, CRAR drifting to ~21% - a continuation of the observed compounding, with PAT growth (~19-22%) running just below AUM growth as NIM compresses modestly. A further BHFL sell-down to 75% would add a one-off gain and lift NCI (not modelled).')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'BAJAJ FINANCE LIMITED - STANDALONE FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Bajaj Finance Limited (NSE: BAJFINANCE / BSE: 500034), '
            'mirroring the structure and methodology of the companion Northern Arc Capital, Manappuram Finance, Sundaram '
            'Finance and Muthoot Finance models. Built from the FY2024 & FY2026 Annual Reports (standalone Ind-AS), the '
            'Q1FY26-Q1FY27 quarterly results + investor presentations, and the Q1FY27 earnings-call summary - all local '
            'source PDFs. See BAF_Financial_Data_Extract.md for full sourcing. Bajaj Finance reports natively in Rs Crore '
            '(Ratios tab: Rs Million). STANDALONE = the pure Bajaj Finance lending NBFC; CONSOLIDATED (which adds Bajaj '
            'Housing Finance + Bajaj Financial Securities) is a memo only.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR26 + Q4FY26 / Q1FY27 PPT + Q1FY27 Call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 40
guid = {
 7:  ('Business', '"A diversified non-bank with a deposit-taking licence" - RBI NBFC-Upper Layer. 15+ lending lines across Consumer, MSME, Commercial, Rural, Gold, Wheels + Deposits + Payments. Single Ind AS 108 segment. Customer franchise 119.33 MM (Mar-26) / 124.43 MM (Jun-26).'),
 8:  ('Credit Rating', 'Domestic AAA/Stable from all four agencies (CRISIL, ICRA, CARE, India Ratings) incl. the fixed-deposit programme; short-term A1+. S&P BBB/Stable/A-2 (upgraded 14-Aug-25); Moody\'s Baa3 CFR/Stable.'),
 9:  ('AUM', 'Standalone AUM Rs 372,986 Cr FY26A (+21%); consolidated group AUM Rs 509,975 Cr (+22%, crossed Rs 5 lakh Cr). Q1FY27 standalone Rs 400,388 Cr (+23%), consolidated Rs 546,944 Cr (+24%).'),
 10: ('Q1FY27 momentum', 'Consolidated PBT Rs 8,149 Cr (+28%), PAT Rs 6,081 Cr (+28%), ROA 4.7%, ROE 20.4%. Record Rs 36,969 Cr AUM growth. FY27 guidance held pending Q2.'),
 11: ('Asset Quality', 'Standalone Ind-AS Stage 3 (GNPA) 1.27% / Net 0.52% Mar-26 (PCR 60%); consolidated GNPA 1.01% / NNPA 0.41% (Bajaj Housing Finance dilutes). Write-offs ~2.5% of loans (accelerated write-off policy). FY26 carried Rs ~1.5k Cr of one-time ECL overlays.'),
 12: ('Profitability (FY26A)', 'Standalone PAT Rs 17,804 Cr (incl. Rs 1,166 Cr net exceptional); ROA (on avg AUF) 5.34%; ROE 18.6%; Opex/NTI 34.3%. Consolidated PAT Rs 19,332 Cr (Rs 20,689 Cr before one-time actions, +24%).'),
 13: ('Capital', 'Standalone CRAR 21.55% Mar-26 (Tier I 20.67%) / 20.90% Jun-26 vs 15% minimum; standalone leverage ~4.3x, consolidated ~4.9x. No BFL equity raise FY23-26. RBI raised consumer-credit risk weight 100% -> 125% in Nov-2023.'),
 14: ('Dividend', 'Rs 6.00/sh FY26A (restated Re 1 FV; incl. Rs 0.60 special from the BHFL-sale gain); ~13% payout. FY26 did a 1:2 stock split + 4:1 bonus (record ~Jun-2025).'),
 15: ('Group / Subsidiaries', 'Bajaj Housing Finance (86.70%, listed HFC) - AUM Rs 140,706 Cr, PAT Rs 2,560 Cr, ROE 12.1%, CRAR 22.46%. Bajaj Financial Securities (100%) - AUM Rs 7,984 Cr, PAT Rs 203 Cr. Modelled standalone only.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Total Income (Rs Cr)', 'PL', 61), 20: ('Net Total Income (Rs Cr)', 'PL', 22),
          21: ('PPOP (Rs Cr)', 'PL', 35), 22: ('PAT (Rs Cr)', 'PL', 54),
          23: ('Net Worth (Rs Cr)', 'BS', 9), 24: ('Total Assets (Rs Cr)', 'BS', 23),
          25: ('Net Advances (Rs Cr)', 'BS', 18)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 26, 'Standalone AUM (Rs Cr)')
label(ws, 27, 'ROAE / ROE (%)')
label(ws, 28, 'ROAA / ROA (%, on avg total assets)')
label(ws, 29, 'NIM (%, of avg IEA)')
label(ws, 30, 'Gross NPA / Stage 3 (%)')
label(ws, 31, 'CRAR (%)')
label(ws, 32, 'EPS (Rs, restated Re 1)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [181800, 246900, 308832]):
    put(ws, f'{c}26', v, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}26', "='Disbursement-AUM'!B7", 'formula')
    elif c in FCST:
        put(ws, f'{c}26', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula')
    put(ws, f'{c}27', f'=+Ratios!{c}102', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}101', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f'=+Ratios!{c}75', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=+Ratios!{c}94', 'formula', bold=True)

section(ws, 34, '3. Tab Map')
tabmap = {
 35: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), Du Pont, management-guidance block.'),
 36: ('Segment Profile', 'Business-line AUM composition (single Ind-AS segment), blended-yield build and instrument cost-of-funds build - the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E. Subsidiary snapshot memo.'),
 37: ('PL', 'Full standalone Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; exceptional items, dividend & per-share blocks.'),
 38: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + borrowing-mix / credit-rating memos.'),
 39: ('Disbursement-AUM', 'Standalone AUM build (on-book + assignment/securitisation gap), franchise & volume metrics, annual history, Q1FY27 reference.'),
 40: ('Quarterly', 'Q1FY26-Q1FY27 (+ FY26 full year) Bajaj Finance standalone quarterly trend, as company-disclosed, with consolidated memo lines.'),
 41: ('Asset Quality', 'Standalone Ind-AS Stage 1/2/3 ECL build anchored to the audited Note-9 disclosure; GNPA/NNPA/PCR; one-time-overlay & write-off memo; bottom-up-vs-PL cross-check.'),
 42: ('Capital Adequacy', 'Tier I / Tier II / RWA / CRAR roll-forward - historical RWA derived so the published CRAR / Tier I % reproduce; consumer-credit 125% risk-weight effect visible.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 44, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone actuals (every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years; historical CRAR reproduces the audited disclosure). Every FY27E-FY30E driver is either (a) calibrated to Bajaj Finance\'s own FY24A-26A ratio history or (b) a clearly-flagged modelled judgement against management\'s long-term corridor (Bajaj Finance gives a 23-25% AUM / 23-24% profit / 4.3-4.7% ROA / 19-21% ROE corridor, not point guidance). KEY JUDGEMENT FLAGS: (1) FY25A/FY26A PAT & ROE are lifted by exceptional gains on selling Bajaj Housing Finance shares (Rs 2,544 Cr / Rs 1,416 Cr); the forecast carries NO exceptional items, so FY27E PAT growth (~19-22%) looks optically soft against the FY25A/FY26A reported base - compare pre-exceptional. (2) A further BHFL sell-down from 86.70% to the 75% MPS floor is a likely FY27-28 event that would book another gain and raise non-controlling interest - treated as a memo, not modelled. (3) Credit cost: FY26A ~2.7% carried ~Rs 1.5k Cr of one-time ECL overlays; the forecast glides 2.30% -> 2.00%, more conservative than management\'s "optimistic" tone and the ~1.9% pre-overlay run-rate. (4) Standalone CRAR drifts toward ~20-21% by FY30E on ~20-24% RWA growth vs ~13-16% payout - a capital raise / faster BHFL dilution becomes live if growth sustains >22%. (5) Consolidated is memo-only - Bajaj Housing Finance (~28% of group AUM, ~2.3% ROA) has a very different profile. Open once in real Excel to confirm a clean recalculation before external use.')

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
