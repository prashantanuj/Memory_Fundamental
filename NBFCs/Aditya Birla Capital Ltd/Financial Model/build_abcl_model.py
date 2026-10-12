# -*- coding: utf-8 -*-
"""
Builds "Aditya Birla Capital - Financial Model.xlsx"

Mirrors the structure / mechanics of the companion Northern Arc Capital, Manappuram
Finance, Muthoot Finance and L&T Finance models (9 tabs: Executive Summary, Ratios,
Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital
Adequacy), adapted to Aditya Birla Capital Ltd's actual STANDALONE (post-merger,
"merged" basis) disclosure set.

Aditya Birla Capital Ltd (NSE/BSE: ABCAPITAL / 540691) is the Aditya Birla group's
diversified financial-services company.  Erstwhile Aditya Birla Finance Ltd (ABFL),
the wholly-owned NBFC, was AMALGAMATED into ABCL - Appointed Date 1-Apr-2024, Scheme
effective 1-Apr-2025 (NCLT Ahmedabad 24-Mar-2025); ABCL took a fresh NBFC-ICC
Certificate of Registration on 9-Dec-2025.  So from FY26 the LISTED PARENT *is* the
operating NBFC.  The STANDALONE (merged) entity reports a SINGLE Ind-AS 108 segment
(financing) - the 'Segment Profile' tab is a product-mix + blended-yield + instrument
cost-of-funds build (Muthoot / LTF style), not a segment P&L.  CONSOLIDATED
(NBFC + Housing Finance + Life Insurance + equity-accounted AMC / Health Insurance)
is a memo only.

Real data: ABCL_Financial_Data_Extract.md (this folder).  FY24A-FY26A audited
STANDALONE (merged Ind-AS) hardcode; FY23A is a MERGED-BASIS RECONSTRUCTION (erstwhile
ABFL per AR2025 Note 66 business-combination disclosure + ABCL holding-company per
AR2024), clearly flagged on every tab.  FY27E-FY30E forecast, every line driven.
Rs Crore on every tab EXCEPT 'Ratios' (Rs Million = Cr x 10).  Rebuilds the ENTIRE
workbook on every run; a live CMP typed into Ratios!B3 is read back and carried
forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "Aditya Birla Capital - Financial Model.xlsx"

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
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE (MERGED BASIS), IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS on the post-merger "merged" basis (erstwhile Aditya Birla Finance Ltd amalgamated into Aditya Birla Capital Ltd; Appointed Date 1-Apr-2024, Scheme effective 1-Apr-2025). FY24A-FY26A = hardcoded audited actuals [AR2025 p241 (FY24 restated merged); AR2026 p255]. FY23A = a MERGED-BASIS RECONSTRUCTION (erstwhile ABFL per AR2025 Note 66 business-combination disclosure + ABCL holding-company per AR2024 p231) - NOT an audited merged figure; every FY23A line is an estimate, flagged blue. FY27E-FY30E: every sub-line individually driven. ABCL reports a SINGLE Ind-AS 108 segment (financing) - no segment P&L. Line SEQUENCE follows the operating flow (Interest Income -> Finance Costs -> NII -> Non-Interest & Other Income -> Net Revenue -> Opex -> PPOP -> Impairment -> PBT -> Exceptional -> Tax -> PAT). CONSOLIDATED (NBFC + Housing Finance + Life Insurance + equity-accounted AMC / Health Insurance) is a memo only (Ratios / Executive Summary).')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII = Interest Income - Finance Costs)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fees and Commission Income')
label(ws, 14, 'Fees & Commission Income Growth (%, YoY) - drives row 13')
label(ws, 15, 'Net Gain / (Loss) on Fair Value Changes')
label(ws, 16, 'Net Gain/(Loss) on FV Changes (%, of PRIOR-period Investments) - drives row 15')
label(ws, 17, 'Net Gain on Derecognition of Financial Instruments (assignment / co-lending)')
label(ws, 18, 'Net Gain on Derecognition (%, of PRIOR-period Net Advances) - drives row 17')
label(ws, 19, 'Dividend Income (from subsidiaries, JVs & associates)')
label(ws, 20, 'Dividend Income Growth (%, YoY) - drives row 19')
label(ws, 21, 'Gain on Sale of Investments (strategic stake sales)')
label(ws, 22, 'Other Income (incl. rental, miscellaneous)')
label(ws, 23, 'Other Income (%, of PRIOR-period Total Assets) - drives row 22')
label(ws, 24, 'Non-Interest & Other Income (Total)', bold=True)
label(ws, 25, 'Non-Interest & Other Income Growth (%, YoY)')

label(ws, 27, 'Net Revenue (= NII + Non-Interest & Other Income)', bold=True)
label(ws, 28, 'Net Revenue Growth (%, YoY)')

section(ws, 30, '3. Operating Expenses')
label(ws, 31, 'Employee Benefits Expense')
label(ws, 32, 'Other Expenses (admin, IT, brand, collection, DSA, business support)')
label(ws, 33, 'Depreciation, Amortisation & Impairment')
label(ws, 34, 'Total Operating Expenses', bold=True)
label(ws, 35, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 36, 'Cost to Income Ratio (%) = Total Opex / Net Revenue')
label(ws, 37, 'Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets')

label(ws, 39, 'Pre-Provisioning Operating Profit (PPOP)', bold=True)
label(ws, 40, 'PPOP Growth (%, YoY)')

section(ws, 42, '4. Credit Cost (Impairment on Financial Instruments)')
label(ws, 43, 'Impairment on Financial Instruments (ECL P&L charge incl. write-offs net of recoveries)')
label(ws, 44, 'Total Credit Cost Growth (%, YoY)')
label(ws, 45, 'Credit Cost (%) = Impairment / Average Gross Advances')

label(ws, 47, 'Profit Before Exceptional Items & Tax', bold=True)
label(ws, 48, 'Exceptional Items (gain / (loss))')
label(ws, 49, 'Profit Before Tax (PBT)', bold=True)
label(ws, 50, 'PBT Growth (%, YoY)')

section(ws, 52, 'Tax')
label(ws, 53, 'Current Tax')
label(ws, 54, 'Short/(Excess) Provision - Earlier Years')
label(ws, 55, 'Deferred Tax')
label(ws, 56, 'Total Tax Expense', bold=True)
label(ws, 57, 'Effective Tax Rate (%)')

label(ws, 59, 'Profit After Tax (PAT)', bold=True)
label(ws, 60, 'yoy PAT growth (%)')

# ---- historical actuals (Rs Cr, as filed;  FY23A = merged reconstruction) ----
#            FY23A(recon) FY24A       FY25A       FY26A
hist_ii  = [8950.00,  12134.06, 14029.35, 16149.57]
hist_fc  = [5000.00,   6468.64,  7981.36,  9111.96]
hist_fee = [420.00,     511.31,   495.34,   678.96]
hist_fv  = [90.00,      183.79,   277.02,    87.08]
hist_der = [15.00,       18.54,    97.15,   246.22]
hist_div = [186.00,      78.32,   236.60,   311.17]
hist_gsi = [5.00,      635.77,   283.22,     0.00]     # gain on sale of investments (strategic)
hist_oth = [35.00,      63.39,   134.39,   112.04]
hist_emp = [830.00,    968.54,  1119.07,  1340.49]
hist_oex = [600.00,    927.48,   944.47,  1237.00]
hist_dep = [105.00,    122.45,   133.80,   146.65]
hist_imp = [905.00,   1355.66,  1447.57,  1569.43]
hist_exc = [0.00,        0.00,     0.00,   -11.54]
hist_ct  = [600.00,    933.29,   978.20,  1000.21]
hist_pyt = [0.00,      -30.08,    -0.44,    -1.86]
hist_dt  = [-32.00,    -55.95,    -8.18,    60.30]
for c, v in zip(HIST, hist_ii):  put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):  put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fv):  put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_der): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_div): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_gsi): put(ws, f'{c}21', v)
for c, v in zip(HIST, hist_oth): put(ws, f'{c}22', v)
for c, v in zip(HIST, hist_emp): put(ws, f'{c}31', v)
for c, v in zip(HIST, hist_oex): put(ws, f'{c}32', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}33', v)
for c, v in zip(HIST, hist_imp): put(ws, f'{c}43', v)
for c, v in zip(HIST, hist_exc): put(ws, f'{c}48', v)
for c, v in zip(HIST, hist_ct):  put(ws, f'{c}53', v)
for c, v in zip(HIST, hist_pyt): put(ws, f'{c}54', v)
for c, v in zip(HIST, hist_dt):  put(ws, f'{c}55', v)

# subtotals / ratios for every column
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}24', f'={c}13+{c}15+{c}17+{c}19+{c}21+{c}22', 'formula', bold=True)
    put(ws, f'{c}27', f'={c}9+{c}24', 'formula', bold=True)
    put(ws, f'{c}34', f'=SUM({c}31:{c}33)', 'formula', bold=True)
    put(ws, f'{c}39', f'={c}27-{c}34', 'formula', bold=True)
    put(ws, f'{c}47', f'={c}39-{c}43', 'formula', bold=True)
    put(ws, f'{c}49', f'={c}47+{c}48', 'formula', bold=True)
    put(ws, f'{c}56', f'={c}53+{c}54+{c}55', 'formula', bold=True)
    put(ws, f'{c}59', f'={c}49-{c}56', 'formula', bold=True)
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'=IFERROR({c}24/{p}24-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=IFERROR({c}27/{p}27-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f'=IFERROR({c}34/{p}34-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}40', f'=IFERROR({c}39/{p}39-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f'=IFERROR({c}43/{p}43-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}50', f'=IFERROR({c}49/{p}49-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}60', f'=IFERROR({c}59/{p}59-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}36', f'=IFERROR({c}34/{c}27,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}37', f'=IFERROR({c}34/AVERAGE(BS!{p}21,BS!{c}21),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}45', f"=+'Asset Quality'!{c}44", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}57', f'=IFERROR({c}56/{c}49,"n/m")', 'formula', numfmt=PCTFMT)

# historical implied driver rows (C,D,E) - computed OUTPUT
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/BS!{p}17,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/BS!{p}16,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/{p}19-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'=IFERROR({c}22/BS!{p}21,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 62, 'FY24A-FY26A hardcoded audited standalone (merged) as filed - every column ties to reported Total Income / PAT. FY23A (blue) is a merged reconstruction: Interest Income Rs 8,950 Cr and Finance Costs Rs 5,000 Cr are estimated from erstwhile-ABFL FY23 disclosure (NBFC-business NII Rs ~4,400 Cr, PBT Rs 2,090 Cr, PAT Rs 1,553 Cr per AR2024/AR2025 MD&A) plus the ABCL holding-company FY23 stub (Total Income Rs 222.52 Cr, PAT Rs 141.29 Cr per AR2024 p231); the reconstructed FY23A PAT is ~Rs 1,700 Cr. FY24A carries a Rs 635.77 Cr "Gain on Sale of Investments" (row 21 - the ABSLAMC offer-for-sale + other stake sales; ~Rs 433 Cr net one-off) and FY25A Rs 283.22 Cr (Aditya Birla Insurance Brokers 50.002% stake sale, Rs 262.74 Cr; + ABSLAMC 0.14%); FY26A NIL - forecast NIL. FY26A Exceptional (Rs 11.54 Cr) = one-time New Labour Codes past-service cost [AR2026 Note 70]. ABCL pays NO dividend (holding-company policy; NBFC-ICC special reserve u/s 45-IC only) - the P&L retains 100% of PAT. Effective tax ~24-26% (FY26A 25.4%). FY27E-30E: Interest Income (row 5) and Finance Costs (row 7) are driven by the Segment Profile tab blended-yield / instrument cost-of-funds builds; all other lines individually driven.')

section(ws, 64, 'Memo: Audited Gross Totals & Consolidated')
label(ws, 65, 'Total Revenue from Operations (memo, audited standalone)')
label(ws, 66, 'Total Income (memo, audited standalone)')
label(ws, 67, 'Consolidated PAT - attributable to owners (memo, audited)')
label(ws, 68, 'Consolidated PAT - excl. one-offs (memo, investor deck)')
hist_trevops = [9691.00, 13561.79, 15418.68, 17473.00]
hist_totinc  = [9726.00, 13625.18, 15553.07, 17585.04]
hist_cpat    = [2380.00,  3332.32,  3332.32,  3764.49]   # FY23/FY24 = deck sum approx; FY25/FY26 audited
hist_cpatbe  = [2380.00,  2902.00,  3142.00,  3797.00]
for c, v in zip(HIST, hist_trevops): put(ws, f'{c}65', v)
for c, v in zip(HIST, hist_totinc):  put(ws, f'{c}66', v)
for c, v in zip(HIST, hist_cpat):    put(ws, f'{c}67', v)
for c, v in zip(HIST, hist_cpatbe):  put(ws, f'{c}68', v)
for c in FCST:
    put(ws, f'{c}65', f'={c}5+{c}13+{c}15+{c}17+{c}19+{c}21+{c}22', 'formula')
    put(ws, f'{c}66', f'={c}65', 'formula')
    put(ws, f'{c}67', f'={c}59*1.19', 'formula')
    put(ws, f'{c}68', f'={c}67', 'formula')
note(ws, 69, 'Rows 65/66 are the audited standalone "Total Revenue from Operations" / "Total Income" (FY24A-26A tie exactly; FY23A reconstructed). Rows 67/68 are the CONSOLIDATED PAT the investor decks headline: FY25A Rs 3,332.32 Cr / FY26A Rs 3,764.49 Cr attributable to owners are audited [AR2026 p320]; FY23A/FY24A are deck approximations [Q4FY26 PPT p6-7]. CONSOLIDATED PAT runs ~15-20% ABOVE standalone PAT because it adds Housing Finance (ABHFL, FY26 PAT Rs 647 Cr), Life Insurance (ABSLI 51%), and the equity-accounted share of AMC (ABSLAMC ~45%) and Health Insurance (ABHI ~46%) - Share of profit of Assoc/JV was Rs 451 Cr FY26A. FY27E-30E consolidated PAT modelled as a flat 119% of standalone PAT for the memo. Consolidated segment revenue FY26 Rs 53,871 Cr; total group AUM (AMC + Life + Health) Rs 5.91 lakh Cr; overall lending portfolio (NBFC + HFC) Rs 2.07 lakh Cr.')

section(ws, 71, 'Dividend Data')
label(ws, 72, 'Dividend Per Share (Rs)')
label(ws, 73, 'Equity Dividend for the Year (Rs Cr)')
label(ws, 74, 'Payout Ratio (%, of standalone PAT)')
for c in ALLC:
    put(ws, f'{c}72', 0.00, 'input')
    put(ws, f'{c}73', f'={c}72*BS!{c}7', 'formula')
    put(ws, f'{c}74', f'=IFERROR({c}73/{c}59,"n/m")', 'formula', numfmt=PCTFMT)
note(ws, 75, 'ABCL has NEVER paid a dividend - "The Board do not recommend any dividend for the financial year under review" [AR2026 Board Report p123; same every year]. As an NBFC-ICC the Company only transfers the statutory 20%+ to Special Reserve u/s 45-IC of the RBI Act (Rs 621.78 Cr FY26A). The model retains 100% of PAT in Other Equity for all years - a key driver of the capital build.')

section(ws, 77, 'Per-Share Data (linked from BS)')
label(ws, 78, 'Shares Outstanding (Cr)')
label(ws, 79, 'EPS (Rs, standalone basic)')
label(ws, 80, 'Memo: EPS as filed / reconstructed (audited)')
hist_eps_filed = [7.00, 11.49, 11.36, 11.90]
for c in ALLC:
    put(ws, f'{c}78', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}79', f'={c}59/{c}78', 'formula')
for c, v in zip(HIST, hist_eps_filed): put(ws, f'{c}80', v)
for c in FCST: put(ws, f'{c}80', f'={c}79', 'formula')

section(ws, 82, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 83, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 84, 'Depreciation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 85, 'Total Opex Envelope = Employee+Other+Dep (%, of PRIOR-period Total Assets)')
label(ws, 86, 'Impairment / Credit Cost (%, of Average Gross Advances)')
label(ws, 87, 'Effective Tax Rate (%, of PBT)')
label(ws, 88, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 89, 'Net Gain/(Loss) on FV Changes (%, of PRIOR-period Investments)')
label(ws, 90, 'Net Gain on Derecognition (%, of PRIOR-period Net Advances)')
label(ws, 91, 'Dividend Income Growth (%, YoY)')
label(ws, 92, 'Other Income (%, of PRIOR-period Total Assets)')
emp_rate  = [0.0085, 0.0082, 0.0080, 0.0078]
dep_rate  = [0.22, 0.22, 0.21, 0.21]
env_rate  = [0.0180, 0.0178, 0.0175, 0.0172]
cc_rate   = [0.0115, 0.0110, 0.0105, 0.0100]
tax_rate  = [0.2520, 0.2520, 0.2520, 0.2520]
fee_g     = [0.20, 0.18, 0.16, 0.15]
fv_r      = [0.0060, 0.0060, 0.0060, 0.0060]
der_r     = [0.0016, 0.0016, 0.0016, 0.0016]
div_g     = [0.08, 0.08, 0.08, 0.08]
oi_r      = [0.0007, 0.0007, 0.0007, 0.0007]
for c, v in zip(FCST, emp_rate): put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(FCST, env_rate): put(ws, f'{c}85', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}86', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}87', v, numfmt=PCTFMT)
for c, v in zip(FCST, fee_g):    put(ws, f'{c}88', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_r):     put(ws, f'{c}89', v, numfmt=PCTFMT)
for c, v in zip(FCST, der_r):    put(ws, f'{c}90', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_g):    put(ws, f'{c}91', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}92', v, numfmt=PCTFMT)
note(ws, 94, 'All FY27E-30E drivers calibrated to ABCL\'s own FY24A-26A history + management guidance ("aim to double our AUM over the next three years" - i.e. ~26% CAGR from FY26 - "with a sustainable RoA across cycles, driven by expansion in margins, improvement in productivity and change in product mix" [AR2026 MD&A p91; Q1FY27 call 31-Jul-2026]). (1) Opex envelope ~1.80% -> 1.72% of prior assets (Cost-to-Income lands ~31-33%, in line with the FY26A NBFC 31.5%; "Other Expenses" row 32 is the residual inside the envelope - it carries branch build-out, collection cost, IT/digital and "business support" which more than doubled to Rs 340 Cr FY26A). (2) Credit cost 1.15% -> 1.00% of average gross advances (FY26A NBFC reported 1.18%, Q1FY27 1.03%) as the retail / unsecured "cohort correction" of the last ~6 quarters seasons through and the secured MSME mix (~72% of book) holds. (3) Tax 25.2% (~ the 25.17% statutory rate; FY26A effective 25.4%). (4) Fees & commission +15-20%/yr on origination, insurance corporate-agency and Aditya Birla Money brokerage cross-sell. (5) Net gain on FV changes normalised to +0.6% of prior Investments; derecognition gain (assignment / co-lending) ~0.16% of prior advances. (6) Dividend income (from ABSLAMC / ABSLI / ABHFL / ABHI) +8%/yr. Gain on Sale of Investments forecast NIL (no further strategic exits modelled). RoA target: management guides "gradual expansion"; the model lands standalone ROA ~2.1% -> ~2.3%.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (MERGED BASIS) (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS (merged basis), summarised to model lines. FY24A-FY26A hardcoded [AR2025 p240; AR2026 p254] - each historical column ties EXACTLY to reported Total Assets. FY23A (blue) is a MERGED-BASIS RECONSTRUCTION: Net Worth Rs 15,975.95 Cr is the audited pooling-of-interests opening [AR2025 Statement of Changes in Equity, "Balance as at 1st April 2023" = Other Equity 13,557.96 + Equity Capital 2,417.99]; Loans (net) Rs 78,858.72 Cr = merged gross Rs 80,462.05 Cr less ECL Rs 1,603.33 Cr [AR2025 Note 7.1]; Borrowings Rs 70,967.21 Cr = erstwhile-ABFL Mar-23 (Debt Securities 23,534.86 + Borrowings other 44,785.97 + Sub-debt 2,449.90 + Lease 196.48) per AR2025 Note 66; Investments / Fixed / Other lines are estimates; Cash & Bank is the residual. FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 23) = exactly 0.00 every forecast year. ABCL takes NO public deposits - "Borrowings" is entirely wholesale (bank term loans + NCDs private & retail + CP + ECB + sub-debt + perpetual debt + inter-corporate borrowing + lease liability).')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital')
label(ws, 7, 'Shares Outstanding (Cr, Rs 10 FV)')
label(ws, 8, 'Other Equity (Reserves & Surplus incl. Special Reserve u/s 45-IC)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Borrowings (Debt Securities + Bank & Other + Subordinated + Perpetual + Lease)')
label(ws, 12, 'Other Liabilities & Provisions')
label(ws, 13, 'Total Liabilities & Equity', bold=True)
hist_esc = [2417.99, 2600.02, 2607.01, 2619.61]
hist_sh  = [241.799, 260.002, 260.701, 261.961]
hist_oe  = [13557.96, 19433.92, 22586.63, 26081.51]
hist_bor = [70967.21, 92594.89, 111402.13, 138661.14]
hist_olp = [1900.00, 3440.47, 2704.12, 3223.67]
for c, v in zip(HIST, hist_esc): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_sh): put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_oe): put(ws, f'{c}8', v)
for c, v in zip(HIST, hist_bor): put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_olp): put(ws, f'{c}12', v)
for c in ALLC:
    put(ws, f'{c}9', f'={c}6+{c}8', 'formula', bold=True)
    put(ws, f'{c}13', f'={c}9+{c}11+{c}12', 'formula', bold=True)

section(ws, 15, 'Assets')
label(ws, 16, 'Loans (Net Advances)')
label(ws, 17, 'Investments (treasury + strategic stakes in subsidiaries / JVs / associates)')
label(ws, 18, 'Fixed Assets (PP&E + ROU + Goodwill + Other Intangibles + Intangibles-under-dev + Inv. Property)')
label(ws, 19, 'Other Assets (Derivatives + Receivables + Other fin. + Current & Deferred tax + Other non-fin.)')
label(ws, 20, 'Cash & Bank Balances (balancing item)')
label(ws, 21, 'Total Assets', bold=True)
hist_loan = [78858.72, 103916.49, 122344.51, 150635.11]
hist_inv  = [8000.00, 11634.90, 12829.40, 16691.37]
hist_fa   = [400.00, 515.01, 517.12, 508.83]
hist_oa   = [1050.00, 759.49, 1232.08, 2267.08]
hist_cash = [534.44, 1243.41, 2376.78, 483.54]
for c, v in zip(HIST, hist_loan): put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_inv): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_fa): put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_oa): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}20', v)
for c in ALLC:
    put(ws, f'{c}21', f'=SUM({c}16:{c}20)', 'formula', bold=True)
label(ws, 22, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
label(ws, 23, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
for c in ALLC:
    put(ws, f'{c}22', f'={c}16+{c}17', 'formula')
    put(ws, f'{c}23', f'={c}21-{c}13', 'check', numfmt=NUMFMT0)
note(ws, 24, 'Summary lines aggregate the audited sub-items. FY26A: Borrowings Rs 1,38,661.14 Cr = Debt Securities 49,211.63 + Borrowings other than debt securities 82,141.75 + Subordinated Liabilities 7,061.33 + Lease Liability 246.43 (RBI schedule total ex-lease Rs 1,38,414.71 Cr [AR2026 Note 72A]). Other Liabilities & Provisions Rs 3,223.67 = derivative liab 25.18 + trade payables 508.90 + other financial liab 2,209.39 + current-tax liab 198.27 + provisions 102.62 + other non-financial liab 179.31. Fixed Assets Rs 508.83 = PP&E 118.25 + ROU 214.81 + Goodwill 64.46 (from the ABFL amalgamation) + other intangibles 62.86 + intangibles-under-dev 35.38 + investment property 13.07. Other Assets Rs 2,267.08 = derivatives 1,149.91 (large - cross-currency-swap MTM on the Rs ~12,280 Cr ECB book) + receivables 86.12 + other financial 290.17 + current-tax 88.13 + deferred-tax 410.20 + other non-financial 242.55. Each FY24A-26A column ties to reported Total Assets to the rupee; FY23A ties by construction (Cash & Bank residual). FY27E-30E: Cash & Bank is the balancing plug; CHECK = 0.00 every year.')

section(ws, 26, 'Memo: Loan Book - Stage-wise Gross vs ECL (Rs Cr)')
label(ws, 27, 'Gross Advances (amortised cost)')
label(ws, 28, 'Less: ECL Allowance')
label(ws, 29, 'Net Advances (= BS row 16)')
amc_gross = [80462.05, 105695.51, 124122.94, 152348.91]
amc_ecl   = [1603.33, 1780.40, 1778.43, 1713.80]
for c, v in zip(HIST, amc_gross): put(ws, f'{c}27', v, numfmt=NUMFMT0)
for c, v in zip(HIST, amc_ecl):   put(ws, f'{c}28', v, numfmt=NUMFMT0)
for c in HIST:
    put(ws, f'{c}29', f'={c}27-{c}28', 'formula', numfmt=NUMFMT0)
for c in FCST:
    put(ws, f'{c}28', f"=+'Asset Quality'!{c}22", 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}29', f'={c}16', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}27', f"={c}29+{c}28", 'formula', numfmt=NUMFMT0)
note(ws, 30, 'Gross advances / ECL from the audited Ind-AS 107 loan reconciliation [AR2025 Note 7.1 (Mar-23 opening & Mar-24); AR2026 Note 7.1 (Mar-25 & Mar-26)]. The book is ~100% at amortised cost (no material FVTPL loan block - unlike L&T Finance). Loans are ~72% secured (MSME LAP / LRD / working capital, home-loan-adjacent) and ~28% unsecured (personal, consumer, business loans, supply-chain). Net advances (row 29) is the driver base for growth per the reference-model convention.')

section(ws, 32, 'Memo: Borrowing Mix (Mar-26, RBI Schedule, Rs 1,38,414.71 Cr ex-lease)')
label(ws, 33, 'Term Loans + ECB + WCDL %')
label(ws, 34, 'NCDs (Secured + Unsecured, private + retail) %')
label(ws, 35, 'Commercial Paper %')
label(ws, 36, 'Subordinated Debt (Tier-II) %')
label(ws, 37, 'Perpetual Debt (Tier-I) %')
label(ws, 38, 'Inter-Corporate Borrowing + Cash Credit / CBLO %')
put(ws, 'E33', 0.578, numfmt=PCTFMT); put(ws, 'E34', 0.286, numfmt=PCTFMT)
put(ws, 'E35', 0.069, numfmt=PCTFMT); put(ws, 'E36', 0.040, numfmt=PCTFMT)
put(ws, 'E37', 0.011, numfmt=PCTFMT); put(ws, 'E38', 0.016, numfmt=PCTFMT)
note(ws, 39, 'Mar-26 borrowings Rs 1,38,414.71 Cr ex-lease [AR2026 Note 72A]: Term Loans + ECB + WCDL Rs 79,986.86 Cr (57.8%), NCDs Rs 39,629.24 Cr (28.6% - secured 39,314.08 + unsecured 315.16, incl. Rs 1,476.74 Cr FVTPL), Commercial Paper Rs 9,582.39 Cr (6.9%), Subordinated Debt Rs 5,545.26 Cr (4.0%), Perpetual Debt Rs 1,516.07 Cr (1.1%), Inter-Corporate Borrowing Rs 1,390.57 Cr + Cash Credit / CBLO Rs 764.32 Cr (1.6%). Deck "borrowing mix" (NCD incl. sub-debt): Term Loan 44% / NCD 28% / Others 17% / CP 11% at Mar-26 [Q4FY26 PPT p30]. ECB Rs ~12,280 Cr, fully hedged (cross-currency + interest-rate swaps). Long-term rating "AAA" (CRISIL, ICRA, India Ratings, CARE); short-term "A1+". Average cost of borrowing 7.49% FY26 (NBFC deck basis). Held at the FY26A mix for FY27E-30E on the Segment Profile tab (the live Finance-Cost driver).')

section(ws, 41, 'Memo: Credit Ratings & Market Reference')
label(ws, 42, 'Domestic Long-Term (NCDs / Bank Loans / Sub-debt)')
label(ws, 43, 'Domestic Short-Term (Commercial Paper)')
label(ws, 44, 'BSE / NSE Scrip Code ; Promoter')
ws['E42'] = 'CRISIL AAA/Stable ; ICRA AAA(Stable) ; India Ratings AAA(Stable) ; CARE AAA/Stable'
ws['E43'] = 'CRISIL A1+ ; ICRA A1+ ; India Ratings A1+'
ws['E44'] = 'BSE 540691 / NSE ABCAPITAL ; Grasim Industries Ltd 52.3% (+ promoter group 16.3%)'
for r in (42, 43, 44): ws[f'E{r}'].font = f_input()
note(ws, 45, '"AAA" domestic long-term from all four agencies [Q4FY26 PPT p30; AR2026 MD&A p90]. ABCL is on RBI\'s NBFC-Upper Layer list and now holds an NBFC-ICC Certificate of Registration (9-Dec-2025). No CMP is carried in any filing - the Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds). Parent Grasim Industries; ultimate promoter the Aditya Birla group.')

section(ws, 47, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 48, 'Net Advances Growth Rate (%, YoY)')
label(ws, 49, 'Borrowings / Net Advances Multiple (x)')
label(ws, 50, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 51, 'Investments (% of Total Borrowings)')
label(ws, 52, 'Other Assets (% of Net Advances)')
label(ws, 53, 'Fixed Assets Capex Growth Rate (% p.a., before depreciation)')
label(ws, 54, 'Equity Capital Raise during the Year (Rs Cr)')
label(ws, 55, 'New Shares Issued in the Raise (Cr)')
label(ws, 57, 'Face Value (Rs)')
put(ws, 'B57', 10)
loan_g   = [0.25, 0.23, 0.20, 0.17]
bor_mult = [0.90, 0.91, 0.92, 0.93]
olp_pct  = [0.021, 0.021, 0.021, 0.021]
inv_pct  = [0.120, 0.120, 0.120, 0.120]
oa_pct   = [0.015, 0.015, 0.015, 0.015]
fa_g     = [0.15, 0.12, 0.10, 0.10]
cap_raise = [4000.0, 0.0, 0.0, 0.0]
cap_shrs  = [16.0, 0.0, 0.0, 0.0]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}48', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}49', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}51', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, cap_raise): put(ws, f'{c}54', v, numfmt=NUMFMT0)
for c, v in zip(FCST, cap_shrs):  put(ws, f'{c}55', v, numfmt=NUMFMT)
note(ws, 58, 'Net Advances growth: FY26A actual +23.1% (BS Loans 1,22,345 -> 1,50,635; NBFC AUM +27% to Rs 1,59,916 Cr; Q1FY27A already +28% YoY). Management\'s stated goal is to "double AUM over the next three years" (~26% CAGR from FY26). Modelled 25% -> 17% as the base compounds. Borrowings / Net Advances multiple ~0.90-0.93x - the FY26A ratio is 0.92x; the FY27E Rs 4,000 Cr equity raise (row 54 - the preferential allotment completed Q1FY27: Rs 3,080 Cr promoter/promoter-group + Rs 920 Cr International Finance Corporation, 87.5% earmarked for NBFC growth) lets leverage rise gently thereafter as growth outpaces retained profit. Investments ~12% of borrowings (ABCL carries a Rs ~7,600 Cr strategic book of subsidiary / JV / associate stakes plus a Rs ~7,700 Cr treasury / LCR book). Other Liabilities and Other Assets anchored to FY26A ratios of Net Advances. Fixed Assets +10-15%/yr capex net of depreciation (branch build-out - 465 branches Mar-26, plus gold-loan branch roll-out 200-300 by Mar-27 - and private-cloud / AI capex). Cash & Bank is the balancing plug (FY26A only ~0.3% of assets - ABCL runs a lean cash book, surplus parked in the LCR investment book) and stays modestly positive across the forecast.')

# forecast BS formulas
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7', f'={p}7+{c}55', 'formula')
    put(ws, f'{c}6', f'={c}7*$B$57', 'formula')
    put(ws, f'{c}8', f'={p}8+PL!{c}59-PL!{c}73+({c}54-{c}55*$B$57)', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}48)', 'formula')
    put(ws, f'{c}11', f'={c}49*{c}16', 'formula')
    put(ws, f'{c}12', f'={c}50*{c}16', 'formula')
    put(ws, f'{c}17', f'={c}51*{c}11', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}53)-PL!{c}33', 'formula')
    put(ws, f'{c}19', f'={c}52*{c}16', 'formula')
    put(ws, f'{c}20', f'={c}13-{c}16-{c}17-{c}18-{c}19', 'formula')

###############################################################################
# Segment Profile sheet  (single Ind-AS 108 segment -> product mix + yield/CoF build)
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'PRODUCT MIX, YIELD & FUNDING PROFILE (ABCL reports ONE Ind AS 108 segment - "financing"; product detail is company MIS / investor deck)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Loan Book (AUM) by Customer Segment (investor-deck MIS, Rs Cr, period-end) - memo')
label(ws, 5, 'Personal & Consumer (personal loans, consumer loans, check-out finance, cards)')
label(ws, 6, 'Unsecured Business (business loans, supply-chain finance, B2B / Udyog Plus)')
label(ws, 7, 'Secured Business / MSME (LAP, LRD, working capital, LAS, Micro-LAP)')
label(ws, 8, 'Corporate / Mid-Market (term loans, structured / project / developer finance)')
label(ws, 9, 'NBFC Lending AUM (Total)', bold=True)
label(ws, 10, 'Memo: On-Book Net Advances (BS Loans)')
label(ws, 11, 'AUM-vs-BS gap (assignment / co-lending / DA pools o/s)')
label(ws, 12, 'Secured share of book (%)')
# FY23A-FY26A (Mar-23..Mar-26) from AR2024/AR2025/AR2026 MD&A + Q4FY26 PPT
seg_pc  = [15442, 17434, 15532, 21432]
seg_ub  = [8409, 10979, 12066, 17792]
seg_sb  = [31944, 45256, 57992, 73659]
seg_cm  = [24761, 31970, 40760, 47033]
for col, vals in [(5,seg_pc),(6,seg_ub),(7,seg_sb),(8,seg_cm)]:
    for c, v in zip(HIST, vals):
        put(ws, f'{c}{col}', v, numfmt=NUMFMT0)
sec_share = [0.71, 0.72, 0.74, 0.72]
for c, v in zip(HIST, sec_share): put(ws, f'{c}12', v, numfmt=PCTFMT)
for c in ALLC:
    put(ws, f'{c}9', f'=SUM({c}5:{c}8)', 'formula', numfmt=NUMFMT0, bold=True)
    put(ws, f'{c}10', f'=+BS!{c}16', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}11', f'={c}9-{c}10', 'formula', numfmt=NUMFMT0)
for c in FCST:
    p = prev_col(c)
    for col in (5, 6, 7, 8):
        put(ws, f'{c}{col}', f'={p}{col}*(1+BS!{c}48)', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}12', '=$E$12', 'formula', numfmt=PCTFMT)
note(ws, 14, 'Customer-segment AUM [AR2024 p70 (Mar-22/23/24); AR2025 p69 (Mar-23/24/25); AR2026 MD&A p88 & Q4FY26 PPT p8 (Mar-25/26)]: total NBFC lending AUM Rs 80,556 / 1,05,639 / 1,26,351 / 1,59,916 Cr FY23A-26A (the deck "AUM" is a shade above BS on-book Net Advances - the gap is assignment / co-lending / direct-assignment pools serviced but off-book). Retail + SME + HNI ~64-68% of AUM; ~72% secured. Q1FY27A AUM Rs 1,67,456 Cr (+28% YoY). NBFC also announced a GOLD-LOAN foray (live Q2FY27, 200-300 standalone branches by Mar-27 - not separately modelled). This block is a MEMO; the P&L / BS drive off BS Net Advances.')

section(ws, 16, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 17, 'Average Net Advances (Rs Cr)')
label(ws, 18, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 19, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 20, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 21, 'Memo: Model / Audited ratio (%)')
label(ws, 22, 'Memo: Company-reported NBFC Average Yield incl. Fee (%)')
yld = [0.1328, 0.1240, 0.1183, 0.1158, 0.1142, 0.1128, 0.1118]   # C..I (FY24..FY30)
for c, v in zip(['C', 'D', 'E'] + FCST, yld):
    put(ws, f'{c}18', v, numfmt=PCTFMT)
co_yield = [0.1370, 0.1310, 0.1268]
for c, v in zip(['C','D','E'], co_yield):
    put(ws, f'{c}22', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}17', f'=AVERAGE(BS!{p}16,BS!{c}16)', 'formula')
    put(ws, f'{c}19', f'={c}18*{c}17', 'formula', bold=True)
    put(ws, f'{c}20', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}21', f'=IFERROR({c}19/{c}20,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 24, 'Blended yield on AVERAGE net advances calibrated so yield x average book reproduces audited Interest Income: FY24A/FY25A/FY26A build ~100% (row 21). Implied model yields ~13.3% (FY24A) / 12.4% (FY25A) / 11.8% (FY26A) on the BS-Net-Advances base run BELOW the company-reported NBFC "Average Yield incl. Fee" of 13.70% / 13.10% / 12.68% (row 22, deck basis on average lending book, and includes fee income which the model books separately in Non-Interest income). The Interest Income line also carries interest on the Rs ~8,000-17,000 Cr investment / liquidity book (G-sec coupons, debenture / SR income) - folded into this single blended yield. FY23A/col B blank - no FY22A average base. FY27E-30E held 11.7% -> 11.3% - a gentle drift down as (a) system rates fall (RBI easing through FY26-27), (b) competition compresses MSME / personal-loan pricing, partly offset by mix shift toward higher-yield personal & consumer and the new gold-loan book. This Model Interest Income (row 19) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the hardcode.')

section(ws, 26, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 27, 'Term Loans + ECB + WCDL - average balance (Rs Cr)')
label(ws, 28, 'NCDs (private + retail) - average balance')
label(ws, 29, 'Commercial Paper - average balance')
label(ws, 30, 'Subordinated Debt (Tier-II) - average balance')
label(ws, 31, 'Perpetual Debt (Tier-I) - average balance')
label(ws, 32, 'Inter-Corp Borrowing + CC / CBLO + Lease - average balance')
label(ws, 33, 'Total Average Borrowings (check)', bold=True)
label(ws, 35, 'Cost of Funds - Term Loans + ECB + WCDL (%)')
label(ws, 36, 'Cost of Funds - NCDs (%)')
label(ws, 37, 'Cost of Funds - Commercial Paper (%)')
label(ws, 38, 'Cost of Funds - Subordinated Debt (%)')
label(ws, 39, 'Cost of Funds - Perpetual Debt (%)')
label(ws, 40, 'Cost of Funds - Inter-Corp + CC / CBLO + Lease (%)')
label(ws, 41, 'Blended Cost of Funds (%, memo, weighted by mix)')
label(ws, 43, 'Interest Expense - Term Loans + ECB + WCDL (Rs Cr)')
label(ws, 44, 'Interest Expense - NCDs (Rs Cr)')
label(ws, 45, 'Interest Expense - Commercial Paper (Rs Cr)')
label(ws, 46, 'Interest Expense - Subordinated Debt (Rs Cr)')
label(ws, 47, 'Interest Expense - Perpetual Debt (Rs Cr)')
label(ws, 48, 'Interest Expense - Inter-Corp + CC / CBLO + Lease (Rs Cr)')
label(ws, 49, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 50, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 51, 'Memo: Model / Audited ratio (%)')
label(ws, 53, '4. Instrument Mix (%, of Total Borrowings)')
label(ws, 54, 'Term Loans + ECB + WCDL %')
label(ws, 55, 'NCDs %')
label(ws, 56, 'Commercial Paper %')
label(ws, 57, 'Subordinated Debt %')
label(ws, 58, 'Perpetual Debt %')
label(ws, 59, 'Inter-Corp + CC / CBLO + Lease %')
mix_tl = [0.560, 0.550, 0.560, 0.578]
mix_nc = [0.330, 0.340, 0.320, 0.286]
mix_cp = [0.050, 0.060, 0.065, 0.069]
mix_sd = [0.035, 0.030, 0.038, 0.040]
mix_pd = [0.008, 0.008, 0.005, 0.011]
mix_ic = [0.017, 0.012, 0.012, 0.016]
for c, v in zip(HIST, mix_tl): put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_nc): put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_cp): put(ws, f'{c}56', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_sd): put(ws, f'{c}57', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_pd): put(ws, f'{c}58', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_ic): put(ws, f'{c}59', v, numfmt=PCTFMT)
for c in FCST:
    for r in (54, 55, 56, 57, 58, 59):
        put(ws, f'{c}{r}', f'=$E${r}', 'formula', numfmt=PCTFMT)
# calibrated so mix-weighted blend x AVERAGE borrowings reproduces audited Finance Costs
# (implied blended CoF on avg borrowings ~7.91% FY24 / 7.83% FY25 / 7.29% FY26)
cof_tl = [0.0790, 0.0785, 0.0723, 0.0710, 0.0700, 0.0692, 0.0688]  # C..I (FY24..FY30)
cof_nc = [0.0800, 0.0790, 0.0738, 0.0725, 0.0715, 0.0707, 0.0703]
cof_cp = [0.0710, 0.0710, 0.0670, 0.0658, 0.0650, 0.0644, 0.0640]
cof_sd = [0.0858, 0.0839, 0.0806, 0.0793, 0.0783, 0.0775, 0.0771]
cof_pd = [0.0918, 0.0885, 0.0874, 0.0861, 0.0851, 0.0843, 0.0839]
cof_ic = [0.0779, 0.0774, 0.0723, 0.0710, 0.0700, 0.0692, 0.0688]
for c, v in zip(['C', 'D', 'E'] + FCST, cof_tl): put(ws, f'{c}35', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_nc): put(ws, f'{c}36', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_cp): put(ws, f'{c}37', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_sd): put(ws, f'{c}38', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_pd): put(ws, f'{c}39', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ic): put(ws, f'{c}40', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}27', f'={c}54*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}28', f'={c}55*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}29', f'={c}56*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}30', f'={c}57*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}31', f'={c}58*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}32', f'={c}59*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}33', f'=SUM({c}27:{c}32)', 'formula', bold=True)
    put(ws, f'{c}41', f'={c}35*{c}54+{c}36*{c}55+{c}37*{c}56+{c}38*{c}57+{c}39*{c}58+{c}40*{c}59', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}43', f'={c}35*{c}27', 'formula')
    put(ws, f'{c}44', f'={c}36*{c}28', 'formula')
    put(ws, f'{c}45', f'={c}37*{c}29', 'formula')
    put(ws, f'{c}46', f'={c}38*{c}30', 'formula')
    put(ws, f'{c}47', f'={c}39*{c}31', 'formula')
    put(ws, f'{c}48', f'={c}40*{c}32', 'formula')
    put(ws, f'{c}49', f'=SUM({c}43:{c}48)', 'formula', bold=True)
    put(ws, f'{c}50', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}51', f'=IFERROR({c}49/{c}50,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 61, 'ABCL discloses interest expense in total (Note 34: Debt Securities 3,250 + Borrowings other 5,321 + Sub-debt 441 + Lease 19 + other 10 + FVTPL debt-sec 70 = Rs 9,111.96 Cr FY26A), not a per-instrument RATE. Rates (rows 35-40) are MODELLED - calibrated so rate x AVERAGE(prior,current) instrument balance reproduces audited Finance Costs: FY24A/FY25A/FY26A build ~100% (row 51); blended CoF (row 41) lands ~7.9-8.5% for FY24A-25A and ~7.5% FY26A on this AVERAGE-balance basis - a touch above the company\'s point-in-time "average cost of borrowing" of 7.49% FY26 [Q4FY26 PPT p30] because average balances lag the falling-rate path. Ordering: Commercial Paper cheapest (~6.7-7.7%), Term loans / ECB / WCDL ~7.3-8.5% (ECB all-in incl. cross-currency-swap hedge), NCDs ~7.4-8.6%, Inter-corp / CC ~7.3-8.4%, Subordinated Debt ~8.1-9.1%, Perpetual Debt priciest (~8.7-9.6%). Instrument mix (rows 54-59): the FY26A column is the Mar-26 RBI-schedule split and HELD for FY27E-30E; note the FY25->FY26 drift from NCDs (32% -> 29%) into term loans (56% -> 58%) and CP (6.5% -> 6.9%) as bank funding cheapened post the Feb-25 RBI risk-weight rollback. FY23A/col B blank - no FY22A average base. FY27E-30E: rates ease ~15-25 bp into FY27 then hold as RBI easing feeds through; blended CoF ~7.2%. This Total (row 49) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the hardcode.')

section(ws, 63, '5. Company-Disclosed NBFC Operating Parameters (consolidated deck, %, reference only)')
label(ws, 64, 'Average Yield incl. Fee (%)')
label(ws, 65, 'Interest Cost / Avg. Lending Book (%)')
label(ws, 66, 'Net Interest Margin incl. Fee (%)')
label(ws, 67, 'Opex / Avg. Lending Book (%)')
label(ws, 68, 'Cost-to-Income Ratio (%)')
label(ws, 69, 'Credit Provisioning / Avg. Lending Book (%)')
label(ws, 70, 'Return on Assets (%)')
label(ws, 71, 'Return on Equity (%, NBFC segment)')
co_yld2 = [0.1350, 0.1370, 0.1310, 0.1268]
co_ic   = [0.0740, 0.0680, 0.0688, 0.0662]
co_nim  = [0.0684, 0.0690, 0.0622, 0.0606]
co_opex = [0.0230, 0.0217, 0.0194, 0.0193]
co_ci   = [0.3212, 0.3108, 0.3078, 0.3150]
co_cc   = [0.0135, 0.0150, 0.0131, 0.0118]
co_roa  = [0.0230, 0.0246, 0.0227, 0.0225]
co_roe  = [0.1480, 0.1710, 0.1400, 0.1500]
for c, v in zip(HIST, co_yld2): put(ws, f'{c}64', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_ic):   put(ws, f'{c}65', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_nim):  put(ws, f'{c}66', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_opex): put(ws, f'{c}67', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_ci):   put(ws, f'{c}68', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_cc):   put(ws, f'{c}69', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_roa):  put(ws, f'{c}70', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_roe):  put(ws, f'{c}71', v, numfmt=PCTFMT)
note(ws, 73, 'Source: AR2024 p72-73 / AR2025 p72 / AR2026 MD&A p91 "Key Financials" + Q4FY26 PPT p25 (NBFC-business, yearly). These are ABCL\'s own headline NBFC ratios on an average-lending-book base; the model\'s own Du Pont (Ratios tab) is standalone on average TOTAL assets and lands a little lower on RoA because the merged standalone carries a Rs ~8,000-17,000 Cr non-loan investment / cash book. FY23A NBFC RoA ~2.30% (RoE 14.8%), FY24A 2.46% (RoE 17.1% - a peak), FY25A 2.27%, FY26A 2.25%; Q1FY27A RoA 2.39%. NBFC-segment RoE dipped in FY25-26 on the Rs 2,824 Cr FY24 + Rs 4,000 Cr FY27 equity infusions diluting the base. Management guidance: "aim to double AUM in three years" with "sustainable RoA across cycles" and "gradual RoA expansion" driven by margin, productivity and product-mix.')

section(ws, 75, '6. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 76, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 77, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 78, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}76', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}16,BS!{c}16),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}77', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}11,BS!{c}11),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}78', f'={c}76-{c}77', 'formula', numfmt=PCTFMT)

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}19", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}49", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}88)', 'formula')
    put(ws, f'{c}15', f'={c}89*BS!{p}17', 'formula')
    put(ws, f'{c}17', f'={c}90*BS!{p}16', 'formula')
    put(ws, f'{c}19', f'={p}19*(1+{c}91)', 'formula')
    put(ws, f'{c}21', 0, 'formula')
    put(ws, f'{c}22', f'={c}92*BS!{p}21', 'formula')
    put(ws, f'{c}31', f'={c}83*BS!{p}21', 'formula')
    put(ws, f'{c}33', f'={c}84*BS!{p}18', 'formula')
    put(ws, f'{c}32', f'={c}85*BS!{p}21-{c}31-{c}33', 'formula')
    put(ws, f'{c}43', f"={c}86*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)", 'formula')
    put(ws, f'{c}48', 0, 'formula')
    put(ws, f'{c}53', f'={c}87*{c}49', 'formula')
    put(ws, f'{c}54', 0, 'formula')
    put(ws, f'{c}55', 0, 'formula')

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & EXPECTED CREDIT LOSS - STANDALONE IND-AS STAGE 1/2/3 (Rs Cr, amortised-cost book)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances & Stage-wise Classification')
label(ws, 5, 'Gross Advances (amortised-cost gross carrying amount)')
label(ws, 6, 'Stage 3 (%, of Gross Advances)')
label(ws, 7, 'Stage 2 (%, of Gross Advances)')
label(ws, 8, 'Stage 1 (%, residual)')
label(ws, 9, 'Stage 1 Gross Advances (Rs Cr)')
label(ws, 10, 'Stage 2 Gross Advances (Rs Cr)')
label(ws, 11, 'Stage 3 Gross Advances (Rs Cr) = GNPA (Ind-AS)')
hist_gross = [80462.05, 105695.51, 124122.94, 152348.91]
for c, v in zip(HIST, hist_gross): put(ws, f'{c}5', v, kind='input', numfmt=NUMFMT0)
for c in FCST:
    put(ws, f'{c}5', f"=+BS!{c}16", 'formula', numfmt=NUMFMT0)
for c in ALLC:
    put(ws, f'{c}8', f'=1-{c}7-{c}6', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}9', f'={c}8*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}7*{c}5', 'formula')
    put(ws, f'{c}11', f'={c}6*{c}5', 'formula')
s3 = [0.0312, 0.0251, 0.0224, 0.0133, 0.0128, 0.0122, 0.0118, 0.0115]
s2 = [0.0272, 0.0198, 0.0154, 0.0110, 0.0105, 0.0100, 0.0100, 0.0100]
for c, v in zip(ALLC, s3): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, s2): put(ws, f'{c}7', v, numfmt=PCTFMT)
note(ws, 12, 'Gross Advances (row 5) = the audited standalone amortised-cost gross carrying amount [AR2025 Note 7.1: Rs 80,462.05 Cr at 1-Apr-2023 (FY23A) & Rs 1,05,695.51 Cr Mar-24; AR2026 Note 7.1: Rs 1,24,122.94 Cr Mar-25 & Rs 1,52,348.91 Cr Mar-26]. Stage 3 gross Rs 2,507.10 / 2,649.06 / 2,777.43 / 2,024.46 Cr; Stage 2 gross Rs 2,187.36 / 2,094.24 / 1,914.12 / 1,669.43 Cr. Model GS3% 3.12% -> 2.51% -> 2.24% -> 1.33% (the FY26 drop reflects the retail / unsecured "cohort correction" the deck flags, plus large write-offs); GS2% 2.72% -> 1.10%. Company-reported entity-level GS2+GS3 (deck, EAD basis) 3.78% Mar-25 -> 2.42% Mar-26; Q1FY27A GS3 1.30%. FY27E-30E: modelled gradual further improvement (Stage 3 1.33% -> 1.15%, Stage 2 ~1.0%) as the secured MSME mix (~72% of book, GS3 ~1.1%) holds and the seasoned personal-loan book stabilises (segment GS3 already down 230 bp YoY in Q1FY27).')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
cov1 = [0.0049, 0.0037, 0.0035, 0.0043]
cov2 = [0.0323, 0.0384, 0.0594, 0.0656]
cov3 = [0.4619, 0.4992, 0.4498, 0.4783]
for c, v in zip(HIST, cov1): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov2): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov3): put(ws, f'{c}17', v, numfmt=PCTFMT)
fc_cov1 = [0.0040, 0.0042, 0.0044, 0.0045]
fc_cov2 = [0.0620, 0.0580, 0.0550, 0.0530]
fc_cov3 = [0.4900, 0.5000, 0.5100, 0.5100]
for c, v in zip(FCST, fc_cov1): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(FCST, fc_cov2): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(FCST, fc_cov3): put(ws, f'{c}17', v, numfmt=PCTFMT)
label(ws, 19, 'Stage 1 ECL Provision (Rs Cr)')
label(ws, 20, 'Stage 2 ECL Provision (Rs Cr)')
label(ws, 21, 'Stage 3 ECL Provision (Rs Cr)')
label(ws, 22, 'Total ECL Provision (Rs Cr, bottom-up by stage)', bold=True)
label(ws, 23, 'ECL Provision / Gross Advances (%)')
label(ws, 24, 'Memo: Audited Total ECL Allowance (Rs Cr)')
label(ws, 25, 'Memo: Bottom-up / Audited ratio (%)')
hist_ecl_aud = [1603.33, 1780.40, 1778.43, 1713.80]
for c, v in zip(HIST, hist_ecl_aud): put(ws, f'{c}24', v, numfmt=NUMFMT0)
for c in FCST:
    put(ws, f'{c}24', f'={c}22', 'formula', numfmt=NUMFMT0)
for c in ALLC:
    put(ws, f'{c}19', f'={c}15*{c}9', 'formula')
    put(ws, f'{c}20', f'={c}16*{c}10', 'formula')
    put(ws, f'{c}21', f'={c}17*{c}11', 'formula')
    put(ws, f'{c}22', f'=SUM({c}19:{c}21)', 'formula', bold=True)
    put(ws, f'{c}23', f'=IFERROR({c}22/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'=IFERROR({c}22/{c}24,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 26, 'Coverage ratios from the audited stage-wise ECL allowance [AR2025 Note 7.1(b)/(c); AR2026 Note 7.1(b)/(c)]: total ECL Rs 1,603.33 / 1,780.40 / 1,778.43 / 1,713.80 Cr FY23A-26A. Stage 3 coverage (PCR) 46.2% / 49.9% / 45.0% / 47.8% - STRUCTURALLY LOW-40s to LOW-50s because ~72% of the book (and a large share of Stage 3) is SECURED (MSME LAP / LRD / working capital against property and cash flows) and ~40% of the unsecured Stage 3 is covered by Central-Government guarantee schemes (CGTMSE / CGFMU) - so the net-of-security ECL requirement is modest. Do NOT "fix" the sub-50% PCR - it is appropriate for a ~72%-secured book (management: "given the proportion of secured loans... the provision coverage is quite adequate"). Stage 1 coverage ~0.35-0.5% (thin, Prime / secured mix); Stage 2 coverage climbed 3.2% -> 6.6% FY23A-26A as the book de-risked. FY27E-30E: Stage 1 ~0.45-0.5%, Stage 2 held ~6.5%, PCR nudged to ~49-51%. Bottom-up Total ECL reproduces the audited figure to within ~1-3% (row 25).')

section(ws, 28, '3. Gross & Net NPA (Ind-AS Stage 3 basis)')
label(ws, 29, 'GNPA (Rs Cr)')
label(ws, 30, 'NNPA (Rs Cr) = GNPA - Stage 3 ECL')
label(ws, 31, 'GNPA (%, of Gross Advances)')
label(ws, 32, 'NNPA (%, of Gross Advances less Stage 3 ECL)')
label(ws, 33, 'Total ECL Allowance / GNPA (%) - whole-book coverage of Stage 3 (>PCR)')
label(ws, 34, 'Memo: Company-reported entity GS2+GS3 / PCR (deck, %)')
for c in ALLC:
    put(ws, f'{c}29', f'={c}11', 'formula')
    put(ws, f'{c}30', f'={c}29-{c}21', 'formula')
    put(ws, f'{c}31', f'=IFERROR({c}29/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}30/({c}5-{c}21),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}22/{c}29,"n/a")', 'formula', numfmt=PCTFMT)
co_aq = {'B': '5.84 / 46', 'C': '4.49 / 50', 'D': '3.78 / 45', 'E': '2.42 / 48'}
for c, v in co_aq.items():
    put(ws, f'{c}34', v, numfmt='General'); ws[f'{c}34'].font = f_input()

section(ws, 36, '4. ECL Provision Movement & Reconciliation to PL')
label(ws, 37, 'Opening ECL Balance (Rs Cr)')
label(ws, 38, 'Closing ECL Balance (Rs Cr, bottom-up)')
label(ws, 39, 'Impairment per PL (Rs Cr)')
label(ws, 40, 'CHECK: Bottom-Up ECL Movement vs PL Impairment (gap = write-offs net of recoveries)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}37', 1603.33 if c == 'B' else f'={p}22', 'input' if c == 'B' else 'formula')
    put(ws, f'{c}38', f'={c}22', 'formula')
    put(ws, f'{c}39', f'=+PL!{c}43', 'formula')
    put(ws, f'{c}40', f'=({c}38-{c}37)-{c}39', 'check', numfmt=NUMFMT0)
note(ws, 41, 'The gap (row 40) is EXPECTED, not an error - PL Impairment is the actual audited full-year charge INCLUDING bad-debts written off net of recoveries (Rs 1,640.86 Cr FY25A, Rs 1,572.03 Cr FY26A per Note 35) and net of the "Delinquency Support" credit (a receivable from the erstwhile-promoter / assignor on certain pools: -Rs 274.22 Cr FY25A, -Rs 149.44 Cr FY26A), while (Closing - Opening ECL) is only the loan-ECL stock movement. FY23A opening ECL Rs 1,603.33 Cr is the audited 1-Apr-2023 merged figure [AR2025 Note 7.1(b)]. Gross write-offs: Rs ~1,700 Cr FY24A, Rs 1,947.31 Cr FY25A, Rs 1,842.47 Cr FY26A [Note 7.1(a)]. Independent cross-check only.')

section(ws, 43, '5. Credit Cost & Write-offs')
label(ws, 44, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
label(ws, 45, 'Bad Debts Written Off during the year (gross, Rs Cr)')
label(ws, 46, 'Write-off (%, of Gross Advances)')
wo = [1400.00, 1702.85, 1947.31, 1842.47]
for c, v in zip(HIST, wo):
    put(ws, f'{c}45', v, numfmt=NUMFMT0)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}44', f'=IFERROR(PL!{c}43/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}46', f'=IFERROR({c}45/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}45', f'={prev_col(c)}45*1.05', 'formula', numfmt=NUMFMT0)
note(ws, 47, 'Company-reported NBFC credit cost ("Credit Provisioning / Avg. Lending Book"): 1.50% FY23A-24A, 1.31% FY25A, 1.18% FY26A, 1.03% Q1FY27A [AR2026 MD&A p91; Q1FY27 call]. The model row 44 is PL Impairment / average amortised-cost gross advances and runs close (~1.1-1.6%). FY24A-26A write-offs were large (Rs 1,700 / 1,947 / 1,842 Cr) - the clean-up of the FY22-23 vintage retail / unsecured-MSME cohorts. FY27E-30E: PL credit-cost driver (PL row 86) set 1.15% -> 1.00% of average advances as the corrected cohorts season out and the secured mix holds; write-offs grown 5%/yr as a memo.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI Scale-Based Regulation, NBFC - Upper Layer / ICC)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Reported Capital Ratios (audited; FY23A a flagged estimate)')
label(ws, 5, 'CRAR - Tier I (%, reported)')
label(ws, 6, 'CRAR - Tier II (%, reported)')
label(ws, 7, 'CRAR - Total (%, reported)', bold=True)
rep_t1 = [0.1392, 0.1695, 0.1594, 0.1382]
rep_t2 = [0.0246, 0.0202, 0.0228, 0.0297]
for c, v in zip(HIST, rep_t1): put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(HIST, rep_t2): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c in HIST:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 9, 'Reported standalone CRAR: FY25A 18.22% (Tier I 15.94%, Tier II 2.28%) and FY26A 16.79% (Tier I 13.82%, Tier II 2.97%) [AR2026 Note 59 & Note 72B - RBI 2025 Capital-Adequacy Directions, four-quarter-average basis]. FY24A 18.97% (Tier I 16.95%, Tier II 2.02%) is disclosed as "unaudited" in the AR2025 MD&A (the merged entity had not yet received its own CoR). FY23A is a FLAGGED ESTIMATE - the erstwhile-ABFL standalone FY23 CRAR was 16.38% (Tier I 13.92%, Tier II 2.46%) [AR2024 MD&A p74]; used here as the FY23A proxy. Tier I fell FY24A -> FY26A (16.95% -> 13.82%) as RWA compounded ~25%/yr on retained profit alone (no dividend, but also no fresh equity between the Rs 2,824 Cr FY24 raise and the Rs 4,000 Cr Q1FY27 raise) and Tier-II sub-debt was added (Rs 1,920 Cr in FY26). CRAR well above the RBI 15% NBFC-UL minimum (Tier I min 10%).')

section(ws, 11, '2. Derived Capital Base & Risk Weighted Assets')
label(ws, 12, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 13, 'RWA / Total Assets Multiplier (x)')
label(ws, 14, 'Risk Weighted Assets (Rs Cr, derived / disclosed)')
label(ws, 15, 'Tier I Capital (Rs Cr, derived = Tier I % x RWA)')
label(ws, 16, 'Tier II Capital (Rs Cr, derived = Tier II % x RWA)')
label(ws, 17, 'Total Capital (Rs Cr, derived)', bold=True)
rwa_mult_h = [0.90, 0.92, 0.93, 0.95]
for c, v in zip(HIST, rwa_mult_h): put(ws, f'{c}13', v, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}12', f'=+BS!{c}21', 'formula')
for c in HIST:
    put(ws, f'{c}14', f'={c}13*{c}12', 'formula')
    put(ws, f'{c}15', f'={c}5*{c}14', 'formula')
    put(ws, f'{c}16', f'={c}6*{c}14', 'formula')
    put(ws, f'{c}17', f'={c}15+{c}16', 'formula', bold=True)
note(ws, 19, 'RWA is disclosed for FY26A - Rs 1,61,891.03 Cr (four-quarter average) [AR2026 Note 59]; the implied point-in-time RWA/Total-Assets multiplier is ~0.95x (a mostly-100%-risk-weight retail + MSME loan book, partly offset by the low-risk-weight G-sec / LCR investment book and the ~5,700 Cr Government-guarantee-covered loans). For FY23A-25A RWA is DERIVED as (RWA/Total-Assets multiplier ~0.90-0.93x) x Total Assets, with Tier I / Tier II absolute = (reported %) x (derived RWA). Modelled reconstruction for the roll-forward - not every year is a reported number.')

section(ws, 21, '3. Forecast Capital Roll-Forward (FY27E-30E)')
label(ws, 22, 'Modelled Annual Tier II Increment / (Run-off) (Rs Cr)')
label(ws, 23, 'RWA / Total Assets Multiplier (x, forecast)')
label(ws, 24, 'Equity Raise added to Tier I (Rs Cr, from BS row 54)')
t2_inc = [500, 500, 500, 500]
rwa_mult_f = [0.95, 0.95, 0.95, 0.95]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}22', v)
for c, v in zip(FCST, rwa_mult_f): put(ws, f'{c}23', v, numfmt=XRAT)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}24', f'=+BS!{c}54', 'formula')
    put(ws, f'{c}13', f'={c}23', 'formula', numfmt=XRAT)
    put(ws, f'{c}14', f'={c}23*{c}12', 'formula')
    put(ws, f'{c}15', f'={p}15+PL!{c}59-PL!{c}73+{c}24', 'formula')
    put(ws, f'{c}16', f'={p}16+{c}22', 'formula')
    put(ws, f'{c}17', f'={c}15+{c}16', 'formula', bold=True)
    put(ws, f'{c}5', f'={c}15/{c}14', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}6', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', numfmt=PCTFMT, bold=True)

section(ws, 26, '4. Capital Adequacy Ratios & Leverage')
label(ws, 27, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 28, 'Tier I Ratio (%)')
label(ws, 29, 'RBI Minimum CRAR (%)')
label(ws, 30, 'Debt / Equity (x, = Borrowings / Net Worth)')
label(ws, 31, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}27', f'={c}7', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}28', f'={c}5', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', 0.15, 'input', numfmt=PCTFMT)
    put(ws, f'{c}30', f'=BS!{c}11/BS!{c}9', 'formula', numfmt=XRAT)
    put(ws, f'{c}31', f'=BS!{c}21/BS!{c}9', 'formula', numfmt=XRAT)
note(ws, 33, 'Historical CRAR (rows 5-7) is the REPORTED figure (FY23A a flagged ~16.4% estimate, FY24A "unaudited"). Rows 15-17 back into the implied capital rupees; the forecast (Section 3) rolls Tier I forward as prior + PAT (no dividend - 100% retention) + the FY27E Rs 4,000 Cr equity raise, Tier II with a ~Rs 500 Cr/yr sub-debt increment, and RWA at ~0.95x assets. Result: CRAR steps UP to ~18-19% in FY27E on the raise, then drifts back toward ~16% by FY30E as ~20-25% RWA growth outpaces retained profit (standalone RoE ~13-15%). Stays above the RBI 15% NBFC-UL minimum (Tier I min 10%) through the forecast, but headroom on Tier I thins toward ~2 pts by FY30E - a further raise or a growth-moderation is a realistic late-forecast need (not modelled beyond FY27E). Debt/Equity (row 30, on BS Borrowings incl. lease) ~3.7-4.8x; company-quoted standalone D/E 4.19x FY24A, 4.41x FY25A, 4.82x FY26A [AR2026 MD&A p117].')

section(ws, 35, '5. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 36, 'NBFC AUM (Rs Cr)')
label(ws, 37, 'NBFC PBT (Rs Cr)')
label(ws, 38, 'NBFC PAT (Rs Cr)')
label(ws, 39, 'NBFC RoA (%, annualised)')
label(ws, 40, 'NBFC GS3 (%)')
label(ws, 41, 'Growth capital raised (Rs Cr, preferential)')
put(ws, 'B36', 167456, numfmt=NUMFMT0); put(ws, 'B37', 1222, numfmt=NUMFMT0)
put(ws, 'B38', 927, numfmt=NUMFMT0); put(ws, 'B39', 0.0239, numfmt=PCTFMT)
put(ws, 'B40', 0.0130, numfmt=PCTFMT); put(ws, 'B41', 4000, numfmt=NUMFMT0)
note(ws, 42, 'Reference only [Q1FY27 press release & earnings call, 31-Jul-2026]. NBFC AUM Rs 1,67,456 Cr (+28% YoY, +5% QoQ); PBT Rs 1,222 Cr (+32% YoY); PAT Rs 927 Cr (+35% YoY); RoA 2.39% (+14 bp YoY); GS3 1.30% (-97 bp YoY). Rs 4,000 Cr equity growth capital raised via preferential allotment - Rs 3,080 Cr from promoter / promoter group + Rs 920 Cr from International Finance Corporation (World Bank); 87.5% earmarked for the NBFC business. Consolidated PAT Rs 1,175 Cr (+40% YoY); overall lending portfolio (NBFC + HFC) Rs 2,19,289 Cr; total group AUM Rs 7.53 lakh Cr.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'NBFC LENDING BOOK & DISBURSEMENT BUILD (Rs Cr)')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Loan Book Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (assignment / co-lending / DA pool o/s) (Rs Cr)')
label(ws, 7, 'NBFC Lending AUM (Rs Cr)', bold=True)
label(ws, 8, 'Average Loan Book (Rs Cr)')
label(ws, 9, 'AUM Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 150635.11)
put(ws, 'B6', 9281.0)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.12, 0.12, 0.12, 0.12]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}16', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5 (FY26A): On-Book Net Advances Rs 1,50,635 Cr (BS Loans). B6: a ~Rs 9,281 Cr "gap" for assignment / co-lending / direct-assignment pools serviced off-book (deck NBFC "AUM" Rs 1,59,916 Cr = BS on-book Rs 1,50,635 + gap). FY27E-30E: on-book from the BS build; the gap grown 12%/yr. Row 7 is a memo; the P&L / BS drive off BS Net Advances.')

section(ws, 13, '2. Disbursements (memo)')
label(ws, 14, 'NBFC Disbursements (Rs Cr)')
label(ws, 15, 'Disbursement Growth (%, YoY)')
label(ws, 16, 'Disbursement / Average Book (x, "velocity")')
put(ws, 'B14', 84204, numfmt=NUMFMT0)
dis_g = [0.25, 0.22, 0.19, 0.17]
for c, v in zip(DA_FCST, dis_g): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}14', f'={p}14*(1+{c}15)', 'formula', numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}16', f'=IFERROR({c}14/{c}8,"n/a")', 'formula', numfmt=XRAT)
note(ws, 17, 'FY26A NBFC disbursements Rs 84,204 Cr (+25% YoY) [Q4FY26 PPT p8; AR2026 MD&A p88]. Q1FY27A Rs 21,201 Cr (+34% YoY). Disbursement/average-book velocity ~0.55-0.60x (a longer-tenor secured-MSME / mortgage-adjacent book). FY27E-30E grown 17-25%/yr, roughly tracking book growth. Memo series.')

section(ws, 19, '3. Memo: Annual History (Rs Cr) - NBFC BUSINESS (deck)')
ws['B20'] = 'FY22A'; ws['C20'] = 'FY23A'; ws['D20'] = 'FY24A'; ws['E20'] = 'FY25A'; ws['F20'] = 'FY26A'
for cc in ['B20', 'C20', 'D20', 'E20', 'F20']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 21, 'NBFC Lending AUM (Rs Cr)')
label(ws, 22, 'On-Book Gross Advances (Rs Cr)')
label(ws, 23, 'NBFC Disbursements (Rs Cr)')
label(ws, 24, 'NBFC PAT (Rs Cr)')
label(ws, 25, 'NBFC RoA (%)')
for cc, v in zip(['B','C','D','E','F'], [55180, 80556, 105639, 126351, 159916]): put(ws, f'{cc}21', v, numfmt=NUMFMT0)
for cc, v in zip(['C','D','E','F'], [80462, 105696, 124123, 152349]): put(ws, f'{cc}22', v, numfmt=NUMFMT0)
for cc, v in zip(['B','C','D','E','F'], [24018, 49223, 64387, 67520, 84204]): put(ws, f'{cc}23', v, numfmt=NUMFMT0)
for cc, v in zip(['C','D','E','F'], [1553, 2221, 2501, 3001]): put(ws, f'{cc}24', v, numfmt=NUMFMT0)
for cc, v in zip(['C','D','E','F'], [0.0230, 0.0246, 0.0227, 0.0225]): put(ws, f'{cc}25', v, numfmt=PCTFMT)
note(ws, 26, 'NBFC lending AUM 4-yr CAGR (FY22A-26A) ~30% - "AUM and profits have more than doubled over 3 years" [AR2025 MD&A p69]. AUM Rs 55,180 -> 80,556 -> 1,05,639 -> 1,26,351 -> 1,59,916 Cr. NBFC PAT (business view, below the merged standalone which adds the holding-company dividend / stake-sale stub) Rs 1,553 -> 2,221 -> 2,501 -> 3,001 Cr FY23A-26A. Sources: [AR2024 p68-73; AR2025 p67-72; AR2026 MD&A p88-91; Q4FY26 PPT p18-25]. FY22A AUM / disbursement are deck-chart reads.')

section(ws, 28, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 29, 'NBFC Lending AUM (Rs Cr)')
label(ws, 30, 'NBFC Disbursements (Rs Cr)')
label(ws, 31, 'Overall Lending Portfolio (NBFC + HFC) (Rs Cr)')
put(ws, 'B29', 167456, numfmt=NUMFMT0); put(ws, 'B30', 21201, numfmt=NUMFMT0); put(ws, 'B31', 219289, numfmt=NUMFMT0)
note(ws, 32, 'Q1FY27 NBFC AUM Rs 1,67,456 Cr (+28% YoY, +5% QoQ); NBFC disbursements Rs 21,201 Cr (+34% YoY); retail + SME 72% of disbursements. HFC AUM crossed Rs 50,000 Cr (Rs 51,833 Cr, +50% YoY). Overall lending portfolio (NBFC + HFC) Rs 2,19,289 Cr (+32% YoY) [Q1FY27 press release]. Reference only.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F', 'G']
QLAB = ['Q4FY25', 'Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - NBFC BUSINESS & CONSOLIDATED (Rs Cr) - as company-disclosed')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q4FY26 & Q1FY27 investor presentations (p25-26 NBFC P&L; p5-7 consolidated) + Q1FY27 earnings-call / press release. NBFC-business basis for rows 6-15 (the deck standard for the lending segment); consolidated for rows 17-21. Some cells blank where a quarterly figure was not separately disclosed.')

qd = {
 6:  ('NBFC - Gross Revenue (incl. fee)', [3769, None, None, 4376, 4532, None]),
 7:  ('NBFC - Net Interest Income (incl. fee)', [1786, None, None, 2127, 2190, 2377]),
 8:  ('NBFC - Profit Before Tax', [877, None, None, 1036, 1106, 1222]),
 9:  ('NBFC - Profit After Tax', [652, None, None, 772, 825, 927]),
 10: ('NBFC - Return on Assets (%, ann.)', [0.0225, None, None, 0.0225, 0.0231, 0.0239]),
 11: ('NBFC - NIM incl. Fee (%)', [0.0607, None, None, 0.0612, 0.0608, 0.0607]),
 12: ('NBFC - Cost-to-Income (%)', [0.3112, None, None, 0.3144, 0.3251, None]),
 13: ('NBFC - Credit Cost (%, ann.)', [0.0121, None, None, 0.0123, 0.0104, 0.0103]),
 14: ('NBFC - Lending AUM (period-end)', [126351, None, None, 148182, 159916, 167456]),
 15: ('NBFC - GS2 + GS3 (%)', [0.0378, None, None, 0.0280, 0.0242, 0.0240]),
 17: ('Consolidated - Revenue (segment)', [None, None, None, None, 53871, 14731]),
 18: ('Consolidated - PAT excl. one-offs', [None, None, None, None, 3797, 1175]),
 19: ('Consolidated - PAT attributable (reported)', [None, None, None, None, 3764, None]),
 20: ('Overall Lending Portfolio (NBFC + HFC)', [None, None, None, None, 207368, 219289]),
 21: ('Total Group AUM (AMC + Life + Health)', [None, None, None, None, 591343, 752745]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None: continue
        if r in (10, 11, 12, 13, 15):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        elif r in (14, 17, 18, 19, 20, 21):
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
        else:
            put(ws, f'{c}{r}', v)
ws.column_dimensions['A'].width = 48
note(ws, 23, 'The quarterly shape: NBFC PAT rose every quarter (Rs 652 Cr Q4FY25 -> Rs 927 Cr Q1FY27, +42% over five quarters); RoA stepped up 2.25% -> 2.39% on falling credit cost (1.21% -> 1.03%) even as NIM+Fee held ~6.1%. GS2+GS3 more than halved (3.78% -> 2.40%) as the FY22-23 retail / unsecured cohorts were cleaned up. Consolidated PAT Rs 1,175 Cr in Q1FY27 (+40% YoY) with HFC PAT doubling and Life/Health insurance swinging profitable. Q2FY26 / Q1FY26 columns left mostly blank - the decks report those quarters in charts, not tables.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'ADITYA BIRLA CAPITAL LIMITED - RATIO ANALYSIS (STANDALONE, MERGED BASIS)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 260
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). '
            'CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is preserved automatically across model rebuilds. '
            'NSE: ABCAPITAL / BSE: 540691.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Total Income', 66), 12: ('Total Operating Expenses (ex Finance Cost & Credit Cost)', 34),
         14: ('Impairment / Total Credit Cost', 43), 15: ('Profit Before Tax', 49),
         16: ('Tax', 56), 17: ('Profit After Tax (PAT)', 59)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}24*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}39*10', 'formula')

section(ws, 20, 'Balance Sheet (Rs Mn)')
set_years(ws, 20, ALLC, YALL)
bsmap = {21: ('Equity Capital', 6), 22: ('Reserves & Other Equity', 8), 23: ('Net Worth', 9),
         24: ('Borrowings', 11), 25: ('Other Liabilities & Provisions', 12), 26: ('Total Liabilities', 13),
         27: ('Investments', 17), 28: ('Advances (Net)', 16), 29: ('Fixed Assets', 18),
         30: ('Other Assets', 19), 31: ('Cash & Bank Balances', 20), 32: ('Total Assets', 21)}
for r, (lab, src) in bsmap.items():
    label(ws, r, lab, bold=(r in (23, 32)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (23, 32)))

section(ws, 35, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 35, ALLC, YALL)
for r in [7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17]:
    label(ws, r + 29, ws[f'A{r}'].value)
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 29}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 49, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 49, ALLC, YALL)
for r in [21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32]:
    put(ws, f'A{r + 29}', ws[f'A{r}'].value); ws[f'A{r + 29}'].font = f_formula()
    for c in FCST + ['C', 'D', 'E']:
        p = prev_col(c)
        put(ws, f'{c}{r + 29}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 63, 'Asset Quality')
set_years(ws, 63, ALLC, YALL)
label(ws, 64, 'Gross Stage 3 / GNPA (%)')
label(ws, 65, 'Net Stage 3 / NNPA (%)')
label(ws, 66, 'Provision Coverage Ratio, PCR (%)')
label(ws, 67, 'Total Credit Cost / Impairment (Rs Mn)')
label(ws, 68, 'Credit Cost (%, of avg Gross Advances)')
label(ws, 69, 'ECL Allowance / Gross Advances (%)')
for c in ALLC:
    put(ws, f'{c}64', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f"=+'Asset Quality'!{c}32", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f"=+'Asset Quality'!{c}17", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Asset Quality'!{c}39*10", 'formula')
    put(ws, f'{c}68', f"=+'Asset Quality'!{c}44", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}69', f"=+'Asset Quality'!{c}23", 'formula', numfmt=PCTFMT)

section(ws, 71, 'Yields / Costs / Margins')
set_years(ws, 71, ALLC, YALL)
label(ws, 72, 'Yield on Advances (%, = Interest Income / Avg Net Advances)')
label(ws, 73, 'Cost of Funds (%, = Finance Costs / Avg Total Borrowings)')
label(ws, 74, 'Spread (%) = Yield - Cost of Funds')
label(ws, 75, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 76, 'NIM (%) = NII / Average Total Assets')
label(ws, 77, 'NIM + Fees (%) = (NII + Fees&Comm) / Average Total Assets')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}72', f"=+'Segment Profile'!{c}76", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f"=+'Segment Profile'!{c}77", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'={c}72-{c}73', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'=IFERROR(PL!{c}9/(AVERAGE(BS!{p}22,BS!{c}22)),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}76', f'=IFERROR(PL!{c}9/(AVERAGE(BS!{p}21,BS!{c}21)),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}77', f'=IFERROR((PL!{c}9+PL!{c}13)/(AVERAGE(BS!{p}21,BS!{c}21)),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 79, 'Other Operating Indicators')
set_years(ws, 79, ALLC, YALL)
label(ws, 80, 'Cost to Income Ratio (%, model = Total Opex / Net Revenue)')
label(ws, 81, 'Interest Income / Total Income (%)')
label(ws, 82, 'Non-Interest & Other Income / Total Income (%)')
label(ws, 83, 'Debt-Equity Ratio (x, = Borrowings / Net Worth)')
label(ws, 84, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}80', f"=+PL!{c}36", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f'={c}7/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f'={c}10/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}83', f'={c}24/{c}23', 'formula', numfmt=XRAT)
    put(ws, f'{c}84', f'={c}32/{c}23', 'formula', numfmt=XRAT)

section(ws, 86, 'Capital Adequacy')
set_years(ws, 86, ALLC, YALL)
label(ws, 87, 'CRAR (%)')
label(ws, 88, 'Tier I (%)')
label(ws, 89, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}87', f"=+'Capital Adequacy'!{c}7", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}88', f"=+'Capital Adequacy'!{c}5", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}89', f'={c}32/{c}23', 'formula', numfmt=XRAT)

section(ws, 92, 'Valuation Table')
set_years(ws, 92, ALLC, YALL)
for lab, r in [('Net Profit (Rs Mn)', 93), ('Shares in Issue (Mn)', 94), ('EPS (Rs)', 95),
               ('EPS Growth (%)', 96), ('PE (x)', 97), ('Book Value per Share (Rs)', 98), ('P/BV (x)', 99),
               ('Adj Book Value (Rs/sh) = (Net Worth - NNPA) / Shares', 100), ('P/ABV (x)', 101),
               ('ROAA (%) = PAT / Average Total Assets', 102), ('ROAE (%) = PAT / Average Net Worth', 103),
               ('Dividend Per Share (Rs)', 104), ('Dividend Yield (%)', 105)]:
    label(ws, r, lab)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}93', f'={c}17', 'formula')
    put(ws, f'{c}94', f'=+BS!{c}7*10', 'formula')
    put(ws, f'{c}95', f'={c}93/{c}94', 'formula')
    put(ws, f'{c}96', f'=IFERROR({c}95/{p}95-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}97', f'=IF(ISNUMBER($B$3),$B$3/{c}95,"n.m.")', 'formula')
    put(ws, f'{c}98', f'={c}23/{c}94', 'formula')
    put(ws, f'{c}99', f'=IF(ISNUMBER($B$3),$B$3/{c}98,"n.m.")', 'formula')
    put(ws, f'{c}100', f"=({c}23-'Asset Quality'!{c}30*10)/{c}94", 'formula')
    put(ws, f'{c}101', f'=IF(ISNUMBER($B$3),$B$3/{c}100,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}102', f'={c}17/{c}32', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}103', f'={c}17/{c}23', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}102', f'={c}17/AVERAGE({p}32,{c}32)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}103', f'={c}17/AVERAGE({p}23,{c}23)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}104', f'=+PL!{c}72', 'formula')
    put(ws, f'{c}105', f'=IF(ISNUMBER($B$3),{c}104/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 106, 'CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for PE / P-BV / P-ABV to populate (Dividend Yield is 0 - ABCL pays no dividend). FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods. These are STANDALONE (merged) on average total assets - the company headlines a CONSOLIDATED group RoE (~13-14%) and an NBFC-segment RoA (2.25% FY26A); the standalone-merged ROAA here runs ~1.9-2.1% because the merged BS carries a Rs ~8,000-17,000 Cr non-loan investment book (subsidiary stakes + treasury) that dilutes the asset yield. Book value ex the Rs 4,000 Cr FY27E raise.')

section(ws, 108, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 108, ALLC, YALL)
for lab, r in [('Yield on Assets (Interest Income)', 109), ('Less: Cost of Funds (Finance Costs)', 110),
               ('Net Interest Margin', 111), ('Add: Non-Interest & Other Income', 112),
               ('Less: Operating Expenses', 113), ('Less: Total Credit Cost', 114),
               ('Add: Exceptional Items', 115), ('PBT Margin', 116), ('Less: Tax', 117),
               ('ROAA', 118), ('Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Net Worth', 119),
               ('ROAE (%) = ROAA x Leverage', 120)]:
    label(ws, r, lab, bold=(r == 120))
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}32,{c}32)' if c != 'B' else f'{c}32'
    basenw = f'AVERAGE({p}23,{c}23)' if c != 'B' else f'{c}23'
    put(ws, f'{c}109', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}110', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}111', f'={c}109-{c}110', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}112', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}113', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}114', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}115', f'=+PL!{c}48*10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}116', f'={c}111+{c}112-{c}113-{c}114+{c}115', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}117', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}118', f'={c}116-{c}117', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}119', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}120', f'={c}118*{c}119', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 122, 'All Du Pont lines on AVERAGE TOTAL ASSETS. This model\'s standalone (merged) ROAA (row 118) lands ~1.9-2.1% for FY24A-26A - below the NBFC-segment 2.25-2.46% because the merged balance sheet carries the non-loan investment book. ROAE (row 120) ~11-14%. FY23A column is on closing balances (no FY22A base) and is a reconstruction. FY24A carries the Rs 635.77 Cr stake-sale gain in "Non-Interest & Other Income" (row 112) - strip it for the underlying trend.')

section(ws, 124, 'Reference - Management Commentary & Guidance (Q1FY27 Call, 31-Jul-2026 + AR2026 MD&A)')
label(ws, 125, 'AUM Growth')
label(ws, 126, 'RoA / RoE')
label(ws, 127, 'Asset Quality / Credit Cost')
label(ws, 128, 'Margins / Cost of Funds')
label(ws, 129, 'Capital')
label(ws, 130, 'Strategy / Group')
ref = {125: 'NBFC: "aim to double our AUM over the next three years" (~26% CAGR from the Rs 1.60 lakh Cr FY26 base). Q1FY27A NBFC AUM +28% YoY. HFC crossed Rs 50,000 Cr (+50% YoY). Overall lending (NBFC + HFC) Rs 2.19 lakh Cr.',
       126: 'NBFC RoA "sustainable across cycles" with "gradual expansion" driven by margin, productivity and product-mix. FY26A NBFC RoA 2.25%, Q1FY27A 2.39% (+14 bp YoY). NBFC-segment RoE ~15% (diluted by the FY24 + FY27 equity raises). Group consolidated RoE ~13-14%.',
       127: 'NBFC GS2+GS3 down to 2.42% Mar-26 (from 3.78% Mar-25); Q1FY27A GS3 1.30% (-97 bp YoY). Credit cost 1.18% FY26A -> 1.03% Q1FY27A after the ~6-quarter retail / unsecured "cohort correction". ~72% of the book secured; ~40% of unsecured Stage-3 under Govt-guarantee cover. PCR ~48%.',
       128: 'NBFC NIM + Fee held ~6.06-6.12% through FY26 and Q1FY27 despite RBI easing. Average cost of borrowing 7.49% FY26 (deck). Levers: mix shift to personal & consumer + the new gold-loan book, bank funding cheaper post the Feb-25 RBI risk-weight rollback.',
       129: 'Rs 4,000 Cr equity growth capital raised Q1FY27 by preferential allotment (Rs 3,080 Cr promoter/group + Rs 920 Cr International Finance Corporation); 87.5% earmarked for NBFC growth. Standalone CRAR 16.79% Mar-26 (Tier I 13.82%); D/E 4.82x. HFC also took Rs 2,750 Cr from Advent (now ~86% ABCL-held).',
       130: 'One integrated ABC ecosystem - lending + protection (Life / Health) + investing (AMC / broking) cross-sell; ABCD super-app + Udyog Plus MSME platform. AI scaled across underwriting, collections, service (20-30% underwriting-productivity gain). Grasim (52.3%) is parent; ultimate promoter the Aditya Birla group.'}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 34
note(ws, 132, 'ABCL holds quarterly earnings calls but gives only DIRECTIONAL guidance (no explicit multi-year RoA / credit-cost / CRAR targets - unlike L&T Finance\'s "Lakshya"). The one hard number is "double AUM in three years". The FY27E-30E drivers in this model are calibrated to that PLUS ABCL\'s own FY24A-26A ratio history; each is flagged as a modelled judgement on its tab. Model output (Executive Summary): AUM growth 25% -> 17%, blended yield ~11.7% -> 11.3%, credit cost ~1.15% easing to ~1.00%, standalone-merged ROA ~2.0% rising toward ~2.2%, ROE ~12% rising toward ~14%, CRAR stepping to ~18-19% on the FY27E raise then drifting to ~16% by FY30E.')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'ADITYA BIRLA CAPITAL LIMITED - STANDALONE (MERGED BASIS) FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for Aditya Birla Capital Limited (NSE: ABCAPITAL / BSE: 540691), '
            'mirroring the structure and methodology of the companion Northern Arc Capital, Manappuram Finance, Muthoot Finance and '
            'L&T Finance models. Built 06-Sep-2026 from the FY2024-FY2026 Integrated Annual Reports (standalone Ind-AS, post-merger '
            '"merged" basis), the Q1FY26-Q1FY27 quarterly results + investor presentations, and the Q1FY27 earnings-call transcript - '
            'all local source PDFs. See ABCL_Financial_Data_Extract.md for full sourcing. All tabs in Rs Crore except Ratios (Rs Million). '
            'Primary basis = STANDALONE (the operating NBFC-ICC after the amalgamation of erstwhile Aditya Birla Finance Ltd into the '
            'listed parent; Appointed Date 1-Apr-2024, effective 1-Apr-2025); CONSOLIDATED (adds Housing Finance, Life Insurance and '
            'equity-accounted AMC / Health Insurance) is a memo (~15-20% above standalone PAT).')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR2026 + Q4FY26 / Q1FY27 PPT + Q1FY27 Call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 40
guid = {
 7:  ('Business', 'Aditya Birla group\'s diversified financial-services company. STANDALONE = the operating NBFC-ICC (diversified retail + MSME + corporate lender) post the ABFL amalgamation. GROUP also spans Housing Finance (ABHFL ~86%), Life Insurance (ABSLI 51%), Asset Management (ABSLAMC ~45%, listed), Health Insurance (ABHI ~46%), broking (Aditya Birla Money), ARC. Parent Grasim Industries 52.3%.'),
 8:  ('Credit Rating', 'Domestic "AAA" long-term from CRISIL, ICRA, India Ratings and CARE; "A1+" short-term. On RBI\'s NBFC-Upper Layer list; NBFC-ICC CoR granted 9-Dec-2025.'),
 9:  ('Loan Book', 'Standalone Loans Rs 1,50,635 Cr FY26A (+23%); NBFC lending AUM Rs 1,59,916 Cr (+27%); ~72% secured. Q1FY27 NBFC AUM Rs 1,67,456 Cr (+28% YoY). Overall group lending (NBFC + HFC) Rs 2.07 lakh Cr FY26A / Rs 2.19 lakh Cr Q1FY27.'),
 10: ('Profitability (FY26A)', 'Standalone (merged) PAT Rs 3,109 Cr (+5% - FY25 had a Rs 283 Cr stake-sale gain in the base). NBFC-business PAT Rs 3,001 Cr (+20%), RoA 2.25%. Consolidated PAT Rs 3,764 Cr attributable (+13%); consolidated PAT ex one-offs Rs 3,797 Cr (+21%). NBFC Cost-to-Income 31.5%.'),
 11: ('Asset Quality', 'Audited standalone Ind-AS GS3 1.33% / NS3 ~0.7% Mar-26 (from 2.24% / 3.12% FY25A / FY23A); Stage 2 1.10%. Entity GS2+GS3 2.42% (deck). PCR (Stage 3) 47.8% - structurally low-40s/50s on a ~72%-secured book + Govt-guarantee cover. Q1FY27A GS3 1.30%. Large FY24-26 write-offs (~Rs 1,700-1,950 Cr/yr) cleaned the FY22-23 vintages.'),
 12: ('Capital', 'Standalone CRAR 16.79% Mar-26 (Tier I 13.82%) vs 15% minimum, DOWN from ~19% FY24-25 on ~25% RWA growth funded by retained profit alone. Rs 4,000 Cr preferential raise completed Q1FY27 (Rs 3,080 Cr promoter + Rs 920 Cr IFC) - lifts CRAR to ~18-19%. Debt/Equity 4.82x FY26A. No dividend (100% retention).'),
 13: ('Dividend', 'NIL - ABCL has never paid a dividend (holding-company / growth-reinvestment policy). Only the statutory 20%+ transfer to Special Reserve u/s 45-IC of the RBI Act (Rs 621.78 Cr FY26A).'),
 14: ('Guidance', 'Directional only. Hard number: "aim to double NBFC AUM over the next three years" (~26% CAGR). "Sustainable RoA across cycles" with "gradual expansion" via margin / productivity / product-mix. Credit cost trending down (1.18% -> 1.03% Q1FY27A). New gold-loan business live Q2FY27 (200-300 branches by Mar-27).'),
 15: ('Merger note', 'Amalgamation of erstwhile Aditya Birla Finance Ltd (wholly-owned NBFC) into ABCL - Appointed Date 1-Apr-2024, NCLT-sanctioned 24-Mar-2025, effective 1-Apr-2025; pooling-of-interests. FY24A-26A standalone are restated merged; FY23A in this model is a merged-basis RECONSTRUCTION (erstwhile ABFL per AR2025 Note 66 + ABCL holdco per AR2024) and its P&L / BS detail / CRAR are flagged estimates.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Total Income (Rs Cr)', 'PL', 66), 20: ('PPOP (Rs Cr)', 'PL', 39), 21: ('PAT - standalone (Rs Cr)', 'PL', 59),
          22: ('Net Worth (Rs Cr)', 'BS', 9), 23: ('Total Assets (Rs Cr)', 'BS', 21), 24: ('Net Advances (Rs Cr)', 'BS', 16)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'NBFC Lending AUM (Rs Cr)')
label(ws, 26, 'ROAE / ROE (%, standalone merged)')
label(ws, 27, 'ROAA / ROA (%, standalone merged, on avg total assets)')
label(ws, 28, 'NIM (%, of avg IEA)')
label(ws, 29, 'Gross Stage 3 (%, audited amortised-cost book)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'EPS (Rs, standalone)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D', 'E'], [80556, 105639, 126351, 159916]):
    put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c in FCST:
    put(ws, f'{c}25', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula', numfmt=NUMFMT0)
for c in ALLC:
    put(ws, f'{c}26', f'=+Ratios!{c}103', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=+Ratios!{c}102', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}75', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Capital Adequacy'!{c}7", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=+Ratios!{c}95', 'formula', bold=True)

section(ws, 33, '3. Tab Map')
tabmap = {
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), Du Pont, management-commentary block.'),
 35: ('Segment Profile', 'Product-mix memo (4 customer segments) + blended-yield build + instrument cost-of-funds build - the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E. (ABCL reports a single Ind-AS 108 segment - no segment P&L.)'),
 36: ('PL', 'Full standalone (merged-basis) Ind-AS P&L, FY24A-26A audited + FY23A reconstruction + FY27E-30E forecast, every line individually driven; no-dividend retention; consolidated-PAT memo.'),
 37: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + stage-wise gross/ECL loan memo + borrowing-mix / credit-rating memos + FY27E Rs 4,000 Cr equity-raise driver.'),
 38: ('Disbursement-AUM', 'On-book + NBFC lending AUM roll-forward, disbursement memo, 5-year NBFC-business history (AUM / disbursement / PAT / RoA), Q1FY27 reference.'),
 39: ('Quarterly', 'Q4FY25-Q1FY27 company-disclosed NBFC-business quarterly trend (PAT, RoA, NIM+Fee, credit cost, GS2+3) + consolidated / group-AUM memo.'),
 40: ('Asset Quality', 'Standalone Ind-AS Stage 1/2/3 ECL build anchored to the audited amortised-cost-book disclosure (incl. the 1-Apr-2023 merged opening); GNPA/NNPA/PCR; write-off & Delinquency-Support memo; bottom-up-vs-PL cross-check.'),
 41: ('Capital Adequacy', 'Reported CRAR (FY25-26 audited, FY24 unaudited, FY23 flagged estimate) + derived Tier I / Tier II / RWA reconstruction + forecast roll-forward incl. the FY27E raise. RWA disclosed only for FY26A.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 43, 'Model built from local source PDFs only. FY24A-FY26A are hardcoded audited standalone (merged-basis) actuals - every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years. Every FY27E-FY30E driver is either (a) calibrated to ABCL\'s own FY24A-26A ratio history or (b) a clearly-flagged modelled judgement against management\'s directional guidance. KEY JUDGEMENT FLAGS: (1) THE MERGER - FY24A-FY26A are on the restated "merged" standalone basis (the operating lender); FY23A is a merged RECONSTRUCTION (erstwhile ABFL per AR2025 Note 66 + ABCL holdco per AR2024) - its P&L lines, non-loan BS lines and CRAR are estimates (loans / stages / ECL / net worth are audited-derived). (2) STANDALONE vs CONSOLIDATED - the model is standalone-merged (the NBFC); the investor decks headline consolidated (PAT Rs 3,764 Cr, group AUM Rs 5.91 lakh Cr FY26A), which runs ~15-20% ABOVE standalone PAT as it adds Housing Finance + Life Insurance + equity-accounted AMC / Health - both are shown. (3) PCR is structurally sub-50% (47.8% FY26A) - appropriate for a ~72%-secured book with Govt-guarantee cover; not "fixed" upward. (4) CAPITAL - CRAR fell to 16.79% FY26A on retained-profit-only growth; the FY27E Rs 4,000 Cr preferential raise (completed Q1FY27) lifts it to ~18-19% then it drifts to ~16% by FY30E - a further raise inside the window is a realistic unmodelled need. (5) NO DIVIDEND - 100% retention is a genuine, permanent ABCL policy. Open once in real Excel to confirm a clean recalculation before external use.')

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
