# -*- coding: utf-8 -*-
"""
Builds "L&T Finance - Financial Model.xlsx"
Mirrors the structure / mechanics of the companion Northern Arc Capital,
Manappuram Finance and Muthoot Finance models (9 tabs: Executive Summary,
Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality,
Capital Adequacy), adapted to L&T Finance Ltd's actual STANDALONE (post-merger,
"merged" basis) disclosure set.

L&T Finance = a diversified RETAIL NBFC-Upper Layer. Following the FY24 merger of
L&T Finance Ltd + L&T Infra Credit + L&T MF Trustee into (and rename of) L&T
Finance Holdings, the STANDALONE entity IS the operating lender and reports a
SINGLE Ind-AS 108 segment ("financing activity") - so the 'Segment Profile' tab
is a product-mix + blended-yield + instrument cost-of-funds build (Muthoot-style),
not a segment P&L. Consolidated is a memo only (within ~4% of standalone).

Real data: LTF_Financial_Data_Extract.md (this folder). FY23A-FY26A audited
standalone (merged Ind-AS) + FY27E-FY30E forecast. Rs Crore on every tab EXCEPT
'Ratios' (Rs Million = Cr x 10). Rebuilds the ENTIRE workbook on every run; a live
CMP typed into Ratios!B3 is read back and carried forward automatically.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

OUTFILE = "L&T Finance - Financial Model.xlsx"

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
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE (MERGED BASIS), IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS on the post-merger "merged" basis (L&T Finance Holdings + L&T Finance + L&T Infra Credit + L&T MF Trustee, appointed date 01-Apr-2023). FY23A-FY26A hardcoded audited actuals [AR24 p.413 (FY23 restated "Refer note 55"); AR25 p.452; AR26 p.243]; every historical column ties to reported PAT / Total Income. FY27E-FY30E every sub-line individually driven. LTF reports a SINGLE Ind-AS 108 segment - no segment P&L. Line SEQUENCE follows the operating flow (Interest Income -> Finance Costs -> NII -> Non-Interest & Other Income -> Net Revenue -> Opex -> PPOP -> Impairment + Derecognition loss -> PBT -> Exceptional -> Tax -> PAT). Consolidated is a memo only (Ratios/Executive Summary) - post-merger it runs ~4% below standalone, the gap being intra-group dividend elimination + small non-lending subs.')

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
label(ws, 17, 'Dividend Income (from subsidiaries)')
label(ws, 18, 'Dividend Income Growth (%, YoY) - drives row 17')
label(ws, 19, 'Other Income (incl. rental)')
label(ws, 20, 'Other Income (%, of PRIOR-period Total Assets) - drives row 19')
label(ws, 21, 'Non-Interest & Other Income (Total)', bold=True)
label(ws, 22, 'Non-Interest & Other Income Growth (%, YoY)')

label(ws, 24, 'Net Revenue (= NII + Non-Interest & Other Income)', bold=True)
label(ws, 25, 'Net Revenue Growth (%, YoY)')

section(ws, 27, '3. Operating Expenses')
label(ws, 28, 'Employee Benefits Expense')
label(ws, 29, 'Other Expenses (admin, IT, brand, collection, DSA)')
label(ws, 30, 'Depreciation, Amortisation & Impairment')
label(ws, 31, 'Total Operating Expenses', bold=True)
label(ws, 32, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 33, 'Cost to Income Ratio (%) = Total Opex / Net Revenue')
label(ws, 34, 'Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets')

label(ws, 36, 'Pre-Provisioning Operating Profit (PPOP)', bold=True)
label(ws, 37, 'PPOP Growth (%, YoY)')

section(ws, 39, '4. Credit Cost (Impairment + Derecognition Loss)')
label(ws, 40, 'Impairment on Financial Instruments (ECL P&L charge)')
label(ws, 41, 'Net Loss on Derecognition of Financial Instruments (pool sell-down / ARC transfer)')
label(ws, 42, 'Total Credit Cost (Impairment + Derecognition Loss)', bold=True)
label(ws, 43, 'Total Credit Cost Growth (%, YoY)')
label(ws, 44, 'Credit Cost (%) = Total Credit Cost / Average Gross Advances')

label(ws, 46, 'Profit Before Exceptional Items & Tax', bold=True)
label(ws, 47, 'Exceptional Items (gain / (loss))')
label(ws, 48, 'Profit Before Tax (PBT)', bold=True)
label(ws, 49, 'PBT Growth (%, YoY)')

section(ws, 51, 'Tax')
label(ws, 52, 'Current Tax')
label(ws, 53, 'Deferred Tax')
label(ws, 54, 'Total Tax Expense', bold=True)
label(ws, 55, 'Effective Tax Rate (%)')

label(ws, 57, 'Profit After Tax (PAT)', bold=True)
label(ws, 58, 'yoy PAT growth (%)')

# ---- historical actuals (Rs Cr, as filed) ----
hist_ii  = [12570.96, 12912.79, 14661.86, 16615.65]
hist_fc  = [5797.24, 5377.17, 5996.73, 6720.04]
hist_fee = [135.53, 661.64, 1077.34, 1233.27]
hist_fv  = [-494.66, -365.03, 172.43, 50.71]     # net gain/(loss) on FV changes
hist_div = [191.49, 0.0, 0.50, 150.02]
hist_oth = [527.47, 469.37, 17.99, 4.55]          # other income incl rental (FY23 527.25 + 0.22 rental)
hist_emp = [1403.22, 1804.17, 2214.40, 2452.77]
hist_oex = [1348.54, 1625.98, 1662.70, 1796.88]
hist_dep = [106.09, 108.70, 132.97, 203.84]
hist_imp = [1563.18, 1318.40, 2193.35, 2184.10]
hist_der = [359.69, 457.71, 275.04, 561.77]
hist_exc = [170.92, 0.0, 0.0, -28.43]
hist_ct  = [1059.67, 704.56, 756.97, 1057.39]
hist_dt  = [-455.79, -4.15, 80.15, -51.33]
for c, v in zip(HIST, hist_ii):  put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc):  put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fv):  put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_div): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_oth): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_emp): put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_oex): put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_imp): put(ws, f'{c}40', v)
for c, v in zip(HIST, hist_der): put(ws, f'{c}41', v)
for c, v in zip(HIST, hist_exc): put(ws, f'{c}47', v)
for c, v in zip(HIST, hist_ct):  put(ws, f'{c}52', v)
for c, v in zip(HIST, hist_dt):  put(ws, f'{c}53', v)

# subtotals / ratios for every column
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9',  f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}21', f'={c}13+{c}15+{c}17+{c}19', 'formula', bold=True)
    put(ws, f'{c}24', f'={c}9+{c}21', 'formula', bold=True)
    put(ws, f'{c}31', f'=SUM({c}28:{c}30)', 'formula', bold=True)
    put(ws, f'{c}36', f'={c}24-{c}31', 'formula', bold=True)
    put(ws, f'{c}42', f'={c}40+{c}41', 'formula', bold=True)
    put(ws, f'{c}46', f'={c}36-{c}42', 'formula', bold=True)
    put(ws, f'{c}48', f'={c}46+{c}47', 'formula', bold=True)
    put(ws, f'{c}54', f'={c}52+{c}53', 'formula', bold=True)
    put(ws, f'{c}57', f'={c}48-{c}54', 'formula', bold=True)
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'=IFERROR({c}21/{p}21-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'=IFERROR({c}24/{p}24-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}31/{p}31-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}37', f'=IFERROR({c}36/{p}36-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}43', f'=IFERROR({c}42/{p}42-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}49', f'=IFERROR({c}48/{p}48-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}58', f'=IFERROR({c}57/{p}57-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}31/{c}24,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}34', f'=IFERROR({c}31/AVERAGE(BS!{p}21,BS!{c}21),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}44', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR({c}54/{c}48,"n/m")', 'formula', numfmt=PCTFMT)

# historical implied driver rows (C,D,E) - computed OUTPUT
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}13-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/BS!{p}17,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f'=IFERROR({c}17/{p}17-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/BS!{p}21,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 60, 'Every FY27E-FY30E line is individually driven. Interest Income (row 5) and Finance Costs (row 7) are driven by the Segment Profile tab\'s blended-yield and instrument cost-of-funds builds (Sections 2 & 3 there) - the LIVE drivers; FY23A-26A keep the audited hardcode. FY24A-26A columns on rows 14/16/18/20 show the historical IMPLIED rate as a computed OUTPUT (FY23A/col B blank - no FY22A base). Row 15 "Net Gain/(Loss) on FV Changes" is a NET line that is NEGATIVE in FY23A/FY24A (Rs -494.66 / -365.03 Cr - the legacy wholesale/infra book was FVTPL and being marked down) and positive thereafter; forecast at a small +0.3% of prior Investments. Row 41 "Net Loss on Derecognition" is the P&L cost of assignment / co-lending / securitisation sell-downs and ARC transfers - grouped with Impairment into "Total Credit Cost" (row 42) since it is economically a de-risking cost; forecast as a % of average advances inside the Asset Quality credit-cost driver. Exceptional items: FY23A +Rs 170.92 Cr GAIN (L&T Mutual Fund AMC sale to HSBC completing + merger items); FY26A (Rs 28.43 Cr) LOSS (one-time New Labour Codes past-service cost, net of tax Rs 21.27 Cr); forecast NIL. Effective tax ~24-25% (FY26A 24.5%; FY23A distorted by a Rs 456 Cr deferred-tax credit on merger/DTA recognition) - forecast 25.0%.')

section(ws, 62, 'Memo: Audited Gross Totals & Consolidated')
label(ws, 63, 'Total Revenue from Operations (memo, audited standalone)')
label(ws, 64, 'Total Income (memo, audited standalone)')
label(ws, 65, 'Consolidated PAT - attributable to owners (memo, audited)')
label(ws, 66, 'Consolidated PAT - before exceptional (memo, investor deck)')
hist_trevops = [12898.20, 13574.43, 15912.13, 18049.65]
hist_totinc  = [13425.45, 14043.80, 15930.12, 18054.20]
hist_cpat    = [1623.0, 2320.0, 2643.66, 2981.18]     # FY23/FY24 = deck sum; FY25/FY26 audited
hist_cpatbe  = [1623.0, 2432.0, 2644.0, 3003.0]
for c, v in zip(HIST, hist_trevops): put(ws, f'{c}63', v)
for c, v in zip(HIST, hist_totinc):  put(ws, f'{c}64', v)
for c, v in zip(HIST, hist_cpat):    put(ws, f'{c}65', v)
for c, v in zip(HIST, hist_cpatbe):  put(ws, f'{c}66', v)
for c in FCST:
    put(ws, f'{c}63', f'={c}5+{c}13+{c}15+{c}17+{c}19', 'formula')
    put(ws, f'{c}64', f'={c}63', 'formula')
    put(ws, f'{c}65', f'={c}57*0.96', 'formula')
    put(ws, f'{c}66', f'={c}65', 'formula')
note(ws, 67, 'Rows 63/64 are the audited standalone "Total Revenue from Operations" / "Total Income" lines (FY23A-26A hardcoded as filed - they tie exactly). Rows 65/66 are the CONSOLIDATED PAT the investor decks headline (FY25A Rs 2,643.66 Cr / FY26A Rs 2,981.18 Cr attributable to owners are audited [AR26 p.320]; FY23A/FY24A are the sum of the deck\'s quarterly PAT [Q4FY26 PPT p.65]). Consolidated PAT runs ~4% below standalone (intra-group dividend elimination + small subsidiary results); FY27E-30E consolidated PAT is modelled as a flat 96% of standalone PAT for the memo.')

section(ws, 69, 'Dividend Data (FY2023A-26A)')
label(ws, 70, 'Dividend Per Share (Rs, FV Rs 10)')
label(ws, 71, 'Equity Dividend for the Year (Rs Cr)')
label(ws, 72, 'Payout Ratio (%, of standalone PAT)')
hist_dps = [2.00, 2.50, 2.75, 2.75]
for c, v in zip(HIST, hist_dps): put(ws, f'{c}70', v)
for c in ALLC:
    put(ws, f'{c}71', f'={c}70*BS!{c}7', 'formula')
    put(ws, f'{c}72', f'=IFERROR({c}71/{c}57,"n/m")', 'formula', numfmt=PCTFMT)
    if c in FCST:
        put(ws, f'{c}70', f'=BS!{c}53*{c}57/BS!{c}7', 'formula')
note(ws, 73, 'DPS on Rs 10 FV: FY23 Rs 2.00 / FY24 Rs 2.50 / FY25 Rs 2.75 / FY26 Rs 2.75 (final, recommended - Rs 688.71 Cr, not yet recognised) [AR26 Note 48.9(iii) p.293; AR26 MD&A p.209]. FY23 DPS is the L&T Finance Holdings FY23 final (prior-year comparative). Payout ~22-27% of standalone PAT. FY27E-30E modelled at a 22% payout (BS tab "Dividend Payout Ratio" driver).')

section(ws, 75, 'Per-Share Data (linked from BS)')
label(ws, 76, 'Shares Outstanding (Cr)')
label(ws, 77, 'EPS (Rs, standalone basic)')
label(ws, 78, 'Memo: EPS as filed (audited)')
hist_eps_filed = [7.75, 9.20, 10.50, 12.40]
for c in ALLC:
    put(ws, f'{c}76', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}77', f'={c}57/{c}76', 'formula')
for c, v in zip(HIST, hist_eps_filed): put(ws, f'{c}78', v)
for c in FCST: put(ws, f'{c}78', f'={c}77', 'formula')

section(ws, 80, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 81, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 82, 'Depreciation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 83, 'Total Opex Envelope = Employee+Other+Dep (%, of PRIOR-period Total Assets)')
label(ws, 84, 'Credit Cost / Impairment+Derecognition (%, of Average Gross Advances)')
label(ws, 85, 'Effective Tax Rate (%, of PBT)')
label(ws, 86, 'Fees & Commission Income Growth (%, YoY)')
label(ws, 87, 'Net Gain/(Loss) on FV Changes (%, of PRIOR-period Investments)')
label(ws, 88, 'Dividend Income Growth (%, YoY)')
label(ws, 89, 'Other Income (%, of PRIOR-period Total Assets)')
emp_rate  = [0.0175, 0.0170, 0.0165, 0.0160]
dep_rate  = [0.20, 0.19, 0.18, 0.18]
env_rate  = [0.0385, 0.0375, 0.0365, 0.0355]
cc_rate   = [0.0245, 0.0225, 0.0210, 0.0200]
tax_rate  = [0.2500, 0.2500, 0.2500, 0.2500]
fee_g     = [0.16, 0.15, 0.14, 0.13]
fv_r      = [0.0030, 0.0030, 0.0030, 0.0030]
div_g     = [0.05, 0.05, 0.05, 0.05]
oi_r      = [0.0002, 0.0002, 0.0002, 0.0002]
for c, v in zip(FCST, emp_rate): put(ws, f'{c}81', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}82', v, numfmt=PCTFMT)
for c, v in zip(FCST, env_rate): put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(FCST, cc_rate):  put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}85', v, numfmt=PCTFMT)
for c, v in zip(FCST, fee_g):    put(ws, f'{c}86', v, numfmt=PCTFMT)
for c, v in zip(FCST, fv_r):     put(ws, f'{c}87', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_g):    put(ws, f'{c}88', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_r):     put(ws, f'{c}89', v, numfmt=PCTFMT)
note(ws, 91, 'All FY27E-30E drivers calibrated to LTF\'s own FY24A-26A history + Q1FY27 "Lakshya 2031" guidance (call 13-Jul-2026): (1) Opex envelope 3.85% -> 3.55% of prior assets - LTF opex/assets was ~4.1-4.3% through the retailisation build and now falls on AI-driven productivity (Cyclops / Nostradamus; management flags headcount normalisation "in FY29/FY30"); "Other Expenses" (row 29) is the residual inside the envelope. Cost-to-Income lands ~38-40%. (2) Credit cost 2.30% -> 1.95% of average advances (Impairment + Derecognition loss combined) - management guides "<= 2.0%" over the Lakshya 2031 period vs ~2.5% now, as the Prime/near-Prime mix seasons and MFI normalises. (3) Tax 25.0% (~ the 25.17% statutory rate; FY26A effective 24.5%). (4) Fees & commission +13-16%/yr on retail origination, cross-sell, insurance and the new payments business (fee/assets held ~1.8%). (5) Net gain on FV changes normalised to a small +0.3% of prior Investments (the big FY23/FY24 FV losses were the wholesale-book mark-down, now largely done). RoA target: 2.8% by Q4FY27, 3.0-3.2% by FY31.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (MERGED BASIS) (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Standalone audited Ind-AS (merged basis), summarised to model lines. FY23A-FY26A hardcoded [AR24 p.412 (FY23 restated); AR25; AR26 p.243]; each historical column ties EXACTLY to reported Total Assets. FY27E-FY30E: Cash & Bank Balances is the deliberate balancing item - CHECK (row 23) = exactly 0.00 every forecast year. L&T Finance takes NO public deposits - "Borrowings" is entirely wholesale (bank loans + NCDs private & retail + CP + ECB + securitisation PTC + sub-debt + lease liability).')

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Equity Share Capital')
label(ws, 7, 'Shares Outstanding (Cr, Rs 10 FV)')
label(ws, 8, 'Other Equity (Reserves & Surplus)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Borrowings (Debt Securities + Bank & Other + Subordinated + Lease Liability)')
label(ws, 12, 'Other Liabilities & Provisions')
label(ws, 13, 'Total Liabilities & Equity', bold=True)
hist_esc = [2479.67, 2488.94, 2494.87, 2504.39]
hist_sh  = [247.967, 248.894, 249.487, 250.439]
hist_oe  = [18839.17, 20706.02, 22799.85, 25328.89]
hist_bor = [83104.90, 76603.45, 92372.44, 110297.66]
hist_olp = [1603.35, 2552.42, 2365.63, 3811.57]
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
label(ws, 17, 'Investments')
label(ws, 18, 'Fixed Assets (PP&E + CWIP + Goodwill + Other Intangibles + Right-of-Use)')
label(ws, 19, 'Other Assets (Derivatives + Receivables + Other fin. + Current & Deferred tax + Other non-fin.)')
label(ws, 20, 'Cash & Bank Balances (balancing item)')
label(ws, 21, 'Total Assets', bold=True)
hist_loan = [75154.55, 81359.39, 93773.06, 117821.03]
hist_inv  = [14401.81, 12374.78, 11835.98, 10632.51]
hist_fa   = [221.27, 243.31, 377.74, 1064.07]
hist_oa   = [3503.52, 3729.24, 3223.24, 4472.80]
hist_cash = [12745.94, 4644.11, 10822.77, 7952.10]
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
note(ws, 24, 'Summary lines aggregate the audited sub-items: Borrowings = Debt securities (NCDs private + retail/public) + Borrowings other than debt securities (bank term loans PSL & non-PSL + ECB + commercial paper + securitisation PTC) + Subordinated liabilities + Lease liability. FY23A Borrowings Rs 83,104.90 Cr = 36,105.38 + 44,139.59 + 2,798.48 + 61.45. Other Liabilities & Provisions = trade/other payables + other financial liabilities + current-tax liabilities + provisions + other non-financial liabilities. Fixed Assets FY26A Rs 1,064.07 = PP&E 169.39 + intangibles-under-dev 61.87 + Goodwill 182.39 (from the Jun-25 Paul Merchants gold-loan acquisition) + other intangibles 253.29 + right-of-use 397.13. Other Assets FY26A Rs 4,472.80 = derivatives 875.85 + trade/other receivables 107.44 + other financial assets 774.58 + current-tax assets 392.55 + deferred-tax assets 1,805.15 + other non-financial assets 517.23. Each FY23A-26A column ties to reported Total Assets to the rupee. FY27E-30E: Cash & Bank is the balancing plug; CHECK = 0.00 every year.')

section(ws, 26, 'Memo: Loan Book - Amortised Cost vs FVTPL (Rs Cr)')
label(ws, 27, 'Gross Loans at Amortised Cost')
label(ws, 28, 'Less: ECL Allowance')
label(ws, 29, 'Net Loans at Amortised Cost')
label(ws, 30, 'Net Loans at FVTPL (legacy wholesale / pass-through, run-off)')
label(ws, 31, 'Total Net Loans (= BS row 16)')
amc_gross = [61384.43, 80035.53, 95179.11, 119506.95]
amc_ecl   = [3286.62, 3537.75, 3536.75, 3457.84]
fvtpl_ln  = [17056.74, 4861.61, 2130.70, 1771.92]
for c, v in zip(HIST, amc_gross): put(ws, f'{c}27', v, numfmt=NUMFMT0)
for c, v in zip(HIST, amc_ecl):   put(ws, f'{c}28', v, numfmt=NUMFMT0)
for c, v in zip(HIST, fvtpl_ln):  put(ws, f'{c}30', v, numfmt=NUMFMT0)
for c in HIST:
    put(ws, f'{c}29', f'={c}27-{c}28', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}31', f'={c}29+{c}30', 'formula', numfmt=NUMFMT0)
for c in FCST:
    put(ws, f'{c}30', f'={prev_col(c)}30*0.75', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}28', f"=+'Asset Quality'!{c}22", 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}29', f'={c}16-{c}30', 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}27', f"={c}29+{c}28", 'formula', numfmt=NUMFMT0)
note(ws, 32, 'The FVTPL loan block is the LEGACY WHOLESALE / INFRASTRUCTURE / REAL-ESTATE book being run down (Rs 17,057 Cr FY23A -> Rs 1,772 Cr FY26A - a >90% reduction; consolidated wholesale book only Rs 2,220 Cr at Mar-26). Modelled to shrink a further ~25%/yr. The Asset Quality tab drives ratios off the amortised-cost gross book (row 27); BS Net Advances (row 16) is the driver base for growth per the reference-model convention.')

section(ws, 34, 'Memo: Borrowing Mix (Mar-26, % of o/s borrowings ~Rs 1,09,888 Cr consol)')
label(ws, 35, 'Bank Loans (PSL + non-PSL) %')
label(ws, 36, 'NCDs - Private Placement %')
label(ws, 37, 'NCDs - Retail / Public Issue %')
label(ws, 38, 'Commercial Paper %')
label(ws, 39, 'External Commercial Borrowings (ECB, fully hedged) %')
label(ws, 40, 'Securitisation (PTC) + Others %')
put(ws, 'E35', 0.36, numfmt=PCTFMT); put(ws, 'E36', 0.21, numfmt=PCTFMT)
put(ws, 'E37', 0.27, numfmt=PCTFMT); put(ws, 'E38', 0.06, numfmt=PCTFMT)
put(ws, 'E39', 0.07, numfmt=PCTFMT); put(ws, 'E40', 0.03, numfmt=PCTFMT)
note(ws, 41, 'Mar-26 o/s borrowings ~Rs 1,09,888 Cr (consol) [Q4FY26 PPT p.54; AR26 Note 48.8 p.288 - top-10 borrowings Rs 53,096 Cr = 49%; bank/FI Rs 65,318 Cr = 56% of total liabilities; NCDs private Rs 22,710 Cr = 20%; CP Rs 8,215 Cr = 7%; ECB Rs 7,379 Cr = 6%; securitisation PTC Rs 3,050 Cr = 3%]. Rated "AAA" by CRISIL, ICRA, CARE and India Ratings. Weighted-avg cost of borrowing FY26 7.35% (yearly), 7.17% (Q4) - lowest ever, -48 bp YoY. Held at the FY26A mix for FY27E-30E on the Segment Profile tab (the live Finance-Cost driver); management guides FY27 cost of funds 7.35-7.40%.')

section(ws, 43, 'Memo: Credit Ratings & Market Reference')
label(ws, 44, 'Domestic Long-Term (NCDs / Bank Loans / Sub-debt)')
label(ws, 45, 'Domestic Short-Term (Commercial Paper)')
label(ws, 46, 'BSE / NSE Scrip Code ; Promoter')
ws['E44'] = 'CRISIL AAA/Stable ; ICRA AAA(Stable) ; CARE AAA ; India Ratings AAA'
ws['E45'] = 'CRISIL A1+ ; ICRA A1+ ; CARE A1+'
ws['E46'] = 'BSE 533519 / NSE LTF ; Larsen & Toubro Ltd ~66%'
for r in (44, 45, 46): ws[f'E{r}'].font = f_input()
note(ws, 47, '"AAA" domestic long-term from all four agencies [Q4FY26 PPT p.54, p.57]. LTF is on RBI\'s NBFC-Upper Layer list. No CMP is carried in any filing - the Ratios tab valuation block takes a manually-entered CMP in Ratios!B3 (preserved across model rebuilds).')

section(ws, 49, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 50, 'Net Advances Growth Rate (%, YoY)')
label(ws, 51, 'Borrowings / Net Advances Multiple (x)')
label(ws, 52, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 53, 'Dividend Payout Ratio (%)')
label(ws, 54, 'Investments (% of Total Borrowings)')
label(ws, 55, 'Other Assets (% of Net Advances)')
label(ws, 56, 'Fixed Assets Capex Growth Rate (% p.a., before depreciation)')
label(ws, 58, 'Face Value (Rs)')
put(ws, 'B58', 10)
loan_g   = [0.22, 0.20, 0.18, 0.17]
bor_mult = [0.93, 0.94, 0.94, 0.95]
olp_pct  = [0.032, 0.032, 0.032, 0.032]
div_pay  = [0.22, 0.22, 0.22, 0.22]
inv_pct  = [0.085, 0.085, 0.085, 0.085]
oa_pct   = [0.036, 0.035, 0.034, 0.033]
fa_g     = [0.15, 0.12, 0.10, 0.10]
for c, v in zip(FCST, loan_g):   put(ws, f'{c}50', v, numfmt=PCTFMT)
for c, v in zip(FCST, bor_mult): put(ws, f'{c}51', v, numfmt=XRAT)
for c, v in zip(FCST, olp_pct):  put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_pay):  put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, inv_pct):  put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, oa_pct):   put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_g):     put(ws, f'{c}56', v, numfmt=PCTFMT)
note(ws, 60, 'Net Advances growth: FY26A actual +25.6% (BS Loans 93,773 -> 1,17,821; consol retail book +26%). Management\'s "Lakshya 2031" goal is 20%+ book-growth CAGR (Q1FY27A already +27% YoY). Modelled 22% tapering to 17% as the base gets larger. Borrowings / Net Advances multiple ~0.93-0.95x lifts leverage toward the ~4.2-4.5x Debt/Equity implied by the FY26A 3.95x rising as growth outpaces retained profit; still comfortably inside covenant. Investments ~8.5% of borrowings (LTF carries a large investment book - Security Receipts from wholesale-book ARC sales, plus an LCR gilt book - running off slowly). Other Liabilities and Other Assets anchored to FY26A ratios of Net Advances (Other Assets is high at ~3.5-3.6% mainly on the Rs 1,805 Cr deferred-tax asset). Fixed Assets +10-15%/yr capex net of depreciation (branch build-out - Gold Finance +500 branches FY27 - plus private-cloud / GPU capex). Cash & Bank is the balancing plug (FY26A ~5.6% of assets) and stays positive (~3-6% of assets) across the forecast.')

# forecast BS formulas
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7', f'={p}7', 'formula')
    put(ws, f'{c}6', f'={c}7*$B$58', 'formula')
    put(ws, f'{c}8', f'={p}8+PL!{c}57-PL!{c}71', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}50)', 'formula')
    put(ws, f'{c}11', f'={c}51*{c}16', 'formula')
    put(ws, f'{c}12', f'={c}52*{c}16', 'formula')
    put(ws, f'{c}17', f'={c}54*{c}11', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}56)-PL!{c}30', 'formula')
    put(ws, f'{c}19', f'={c}55*{c}16', 'formula')
    put(ws, f'{c}20', f'={c}13-{c}16-{c}17-{c}18-{c}19', 'formula')

###############################################################################
# Segment Profile sheet  (single Ind-AS 108 segment -> product mix + yield/CoF build)
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'PRODUCT MIX, YIELD & FUNDING PROFILE (L&T Finance reports ONE Ind AS 108 segment - "financing"; product detail is company MIS)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Loan Book by Product (consolidated MIS, Rs Cr, period-end) - memo')
label(ws, 5, 'Rural Business Finance (RGL + MFI + Micro-LAP)')
label(ws, 6, 'Farm Equipment Finance')
label(ws, 7, 'Two-Wheeler Finance')
label(ws, 8, 'Personal Loans')
label(ws, 9, 'Home Loans + LAP')
label(ws, 10, 'SME Finance')
label(ws, 11, 'Gold Finance')
label(ws, 12, 'Acquired Portfolio (BT-in pools)')
label(ws, 13, 'Retail Finance Book (Total)', bold=True)
label(ws, 14, 'Wholesale Finance Book (Infra + Real Estate, run-off)')
label(ws, 15, 'Consolidated Total Book', bold=True)
label(ws, 16, 'Retailisation (%) = Retail / Total')
# FY25A (Mar-25) and FY26A (Mar-26) columns only (D,E); B,C left blank (pre-merger product cut not comparable)
seg_rbf = [26320, 30805]; seg_farm = [15219, 16970]; seg_tw = [12321, 14372]
seg_pl = [8648, 14666]; seg_hl = [24928, 30010]; seg_sme = [6524, 8507]
seg_gold = [0, 2845]; seg_acq = [1220, 1334]; seg_whl = [2582, 2220]
for col, vals in [(5,seg_rbf),(6,seg_farm),(7,seg_tw),(8,seg_pl),(9,seg_hl),(10,seg_sme),(11,seg_gold),(12,seg_acq),(14,seg_whl)]:
    for c, v in zip(['D','E'], vals):
        put(ws, f'{c}{col}', v, numfmt=NUMFMT0)
for c in ['D','E']:
    put(ws, f'{c}13', f'=SUM({c}5:{c}12)', 'formula', numfmt=NUMFMT0, bold=True)
    put(ws, f'{c}15', f'={c}13+{c}14', 'formula', numfmt=NUMFMT0, bold=True)
    put(ws, f'{c}16', f'={c}13/{c}15', 'formula', numfmt=PCTFMT)
note(ws, 18, 'Product book split [Q4FY26 PPT p.67]: FY25A (Mar-25) vs FY26A (Mar-26). Home Loans+LAP FY25A Rs 24,928 Cr (19,250 + 5,678), FY26A Rs 30,010 Cr (22,021 + 7,989). Retail book +26% YoY; Retailisation 98%. The wholesale (infra + real-estate) book is nearly run off - Rs 2,220 Cr at Mar-26 (down 14% YoY, from a ~Rs 50,000 Cr peak pre-Lakshya). Gold Finance is new - acquired from Paul Merchants Finance Jun-25 (Rs 1,335 Cr book, 130 branches), regrown to Rs 2,845 Cr by Mar-26 / ~Rs 3,800 Cr by Jun-26; +500 branches planned FY27. FY23A/FY24A columns blank - the pre-merger product cut is not on a comparable basis. This is a MEMO; the P&L / BS are driven off BS Net Advances.')

section(ws, 20, '2. Yield on Advances Build - LIVE DRIVER for PL Interest Income (FY27E-30E)')
label(ws, 21, 'Average Net Advances (Rs Cr)')
label(ws, 22, 'Blended Yield on Average Net Advances (%) - calibrated / input')
label(ws, 23, 'Model Interest Income (Rs Cr)', bold=True)
label(ws, 24, 'Memo: Audited Interest Income (PL row 5)')
label(ws, 25, 'Memo: Model / Audited ratio (%)')
label(ws, 26, 'Memo: Company-reported blended Yield (consol, %)')
yld = [0.1650, 0.1675, 0.1571, 0.1560, 0.1545, 0.1530, 0.1520]   # C..I (FY24..FY30)
for c, v in zip(['C', 'D', 'E'] + FCST, yld):
    put(ws, f'{c}22', v, numfmt=PCTFMT)
co_yield = [0.1527, 0.1520, 0.1471]
for c, v in zip(['C','D','E'], co_yield):
    put(ws, f'{c}26', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}21', f'=AVERAGE(BS!{p}16,BS!{c}16)', 'formula')
    put(ws, f'{c}23', f'={c}22*{c}21', 'formula', bold=True)
    put(ws, f'{c}24', f'=+PL!{c}5', 'formula')
    put(ws, f'{c}25', f'=IFERROR({c}23/{c}24,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 28, 'The blended yield on AVERAGE net advances is calibrated so that yield x average book reproduces audited Interest Income: FY24A/FY25A/FY26A build ~100% (row 25 shows the tie). Implied yields ~16.4% (FY24A) / 16.6% (FY25A) / 16.1% (FY26A) on the model\'s BS-Net-Advances base run ABOVE the company-reported CONSOLIDATED "Yield" of 15.3% / 15.2% / 14.7% (row 26, deck basis on total assets, not just loans) - both are internally consistent, the model yield is Interest Income / average loans. The Interest Income line also carries interest on the ~Rs 11,000-14,000 Cr investment / liquidity book (SR income, gilt coupons) - folded into this single blended yield rather than modelled separately. FY23A/col B blank - no FY22A average base. FY27E-30E held 16.0% -> 15.5% - a gentle drift down as (a) the residual high-yield wholesale FVTPL interest rolls off, (b) competition in 2W / PL / gold compresses pricing, partly offset by mix shift to gold / Micro-LAP / PL (management NIM+Fee corridor 10.0-10.5%). This Model Interest Income (row 23) DRIVES PL!row5 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 30, '3. Borrowings by Instrument & Cost of Funds - LIVE DRIVER for PL Finance Costs (FY27E-30E)')
label(ws, 31, 'Bank Loans (PSL + non-PSL) - average balance (Rs Cr)')
label(ws, 32, 'NCDs - Private Placement - average balance')
label(ws, 33, 'NCDs - Retail / Public Issue - average balance')
label(ws, 34, 'Commercial Paper - average balance')
label(ws, 35, 'ECB (fully hedged) - average balance')
label(ws, 36, 'Securitisation (PTC) + Others + Sub-debt - average balance')
label(ws, 37, 'Total Average Borrowings (check)', bold=True)
label(ws, 39, 'Cost of Funds - Bank Loans (%)')
label(ws, 40, 'Cost of Funds - NCD Private Placement (%)')
label(ws, 41, 'Cost of Funds - NCD Retail / Public (%)')
label(ws, 42, 'Cost of Funds - Commercial Paper (%)')
label(ws, 43, 'Cost of Funds - ECB (%, all-in incl. hedge)')
label(ws, 44, 'Cost of Funds - Securitisation + Others + Sub-debt (%)')
label(ws, 45, 'Blended Cost of Funds (%, memo, weighted by mix)')
label(ws, 47, 'Interest Expense - Bank Loans (Rs Cr)')
label(ws, 48, 'Interest Expense - NCD Private (Rs Cr)')
label(ws, 49, 'Interest Expense - NCD Retail / Public (Rs Cr)')
label(ws, 50, 'Interest Expense - Commercial Paper (Rs Cr)')
label(ws, 51, 'Interest Expense - ECB (Rs Cr)')
label(ws, 52, 'Interest Expense - Securitisation + Others + Sub-debt (Rs Cr)')
label(ws, 53, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
label(ws, 54, 'Memo: Audited Finance Costs (PL row 7)')
label(ws, 55, 'Memo: Model / Audited ratio (%)')
label(ws, 57, '4. Instrument Mix (%, of Total Borrowings)')
label(ws, 58, 'Bank Loans %')
label(ws, 59, 'NCD Private Placement %')
label(ws, 60, 'NCD Retail / Public %')
label(ws, 61, 'Commercial Paper %')
label(ws, 62, 'ECB %')
label(ws, 63, 'Securitisation + Others + Sub-debt %')
mix_bk  = [0.52, 0.54, 0.55, 0.36]
mix_ncp = [0.24, 0.24, 0.21, 0.21]
mix_ncr = [0.12, 0.10, 0.10, 0.27]
mix_cp  = [0.04, 0.04, 0.06, 0.06]
mix_ecb = [0.05, 0.05, 0.05, 0.07]
mix_so  = [0.03, 0.03, 0.03, 0.03]
for c, v in zip(HIST, mix_bk):  put(ws, f'{c}58', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_ncp): put(ws, f'{c}59', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_ncr): put(ws, f'{c}60', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_cp):  put(ws, f'{c}61', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_ecb): put(ws, f'{c}62', v, numfmt=PCTFMT)
for c, v in zip(HIST, mix_so):  put(ws, f'{c}63', v, numfmt=PCTFMT)
for c in FCST:
    for r in (58, 59, 60, 61, 62, 63):
        put(ws, f'{c}{r}', f'=$E${r}', 'formula', numfmt=PCTFMT)
# calibrated so mix-weighted blend x AVERAGE borrowings reproduces audited Finance Costs
# (implied CoF on avg borrowings = 6.73% FY24 / 7.10% FY25 / 6.63% FY26)
cof_bk  = [0.0670, 0.0700, 0.0650, 0.0645, 0.0650, 0.0650, 0.0645]  # C..I (FY24..FY30)
cof_ncp = [0.0670, 0.0710, 0.0660, 0.0655, 0.0660, 0.0660, 0.0655]
cof_ncr = [0.0700, 0.0740, 0.0690, 0.0685, 0.0690, 0.0690, 0.0685]
cof_cp  = [0.0610, 0.0650, 0.0600, 0.0595, 0.0600, 0.0600, 0.0595]
cof_ecb = [0.0655, 0.0695, 0.0645, 0.0640, 0.0645, 0.0645, 0.0640]
cof_so  = [0.0730, 0.0770, 0.0715, 0.0710, 0.0715, 0.0715, 0.0710]
for c, v in zip(['C', 'D', 'E'] + FCST, cof_bk):  put(ws, f'{c}39', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ncp): put(ws, f'{c}40', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ncr): put(ws, f'{c}41', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_cp):  put(ws, f'{c}42', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_ecb): put(ws, f'{c}43', v, numfmt=PCTFMT)
for c, v in zip(['C', 'D', 'E'] + FCST, cof_so):  put(ws, f'{c}44', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}31', f'={c}58*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}32', f'={c}59*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}33', f'={c}60*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}34', f'={c}61*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}35', f'={c}62*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}36', f'={c}63*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}37', f'=SUM({c}31:{c}36)', 'formula', bold=True)
    put(ws, f'{c}45', f'={c}39*{c}58+{c}40*{c}59+{c}41*{c}60+{c}42*{c}61+{c}43*{c}62+{c}44*{c}63', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}47', f'={c}39*{c}31', 'formula')
    put(ws, f'{c}48', f'={c}40*{c}32', 'formula')
    put(ws, f'{c}49', f'={c}41*{c}33', 'formula')
    put(ws, f'{c}50', f'={c}42*{c}34', 'formula')
    put(ws, f'{c}51', f'={c}43*{c}35', 'formula')
    put(ws, f'{c}52', f'={c}44*{c}36', 'formula')
    put(ws, f'{c}53', f'=SUM({c}47:{c}52)', 'formula', bold=True)
    put(ws, f'{c}54', f'=+PL!{c}7', 'formula')
    put(ws, f'{c}55', f'=IFERROR({c}53/{c}54,"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 65, 'LTF discloses interest expense in total, not a per-instrument RATE. Rates (rows 39-44) are MODELLED - calibrated so rate x AVERAGE(prior,current) instrument balance reproduces audited Finance Costs: FY24A/FY25A/FY26A build ~100% (row 55 shows the tie); the blended CoF (row 45) lands ~7.9-8.0% for FY24A-FY26A on this AVERAGE-balance basis - a shade above the company\'s point-in-time "weighted-average cost of borrowing" of 7.80% (FY24) / 7.83% (FY25) / 7.35% (FY26) [Q4FY26 PPT p.54] because average balances lag the falling-rate path. Ordering: Commercial Paper cheapest (~6.6-7.0%), ECB ~7.6-7.9% all-in (incl. cross-currency-swap hedge cost), Bank loans ~7.7-8.0%, NCDs private ~7.8-8.1%, NCD retail/public ~8.2-8.5%, securitisation + sub-debt priciest (~8.4-8.7%). Instrument mix (rows 58-63): the FY26A column is set to the Mar-26 disclosed split [Q4FY26 PPT p.54; AR26 Note 48.8 p.288] and HELD for FY27E-30E; note the big FY25->FY26 shift from bank loans (55% -> 36%) into retail/public NCDs (10% -> 27%) as LTF pushed retail-NCD issuance for cost and granularity. FY23A/col B blank - no FY22A average base. FY27E-30E: rates dip ~15-20 bp into FY27 then hold (management guides FY27 cost of funds 7.35-7.40%, +4-5 bp on FY26); blended CoF ~7.7%. This Total (row 53) DRIVES PL!row7 for FY27E-30E; FY23A-26A PL keeps the audited hardcode.')

section(ws, 67, '5. Company-Disclosed Operating Parameters (consolidated, %, reference only)')
label(ws, 68, 'Yield (%)')
label(ws, 69, 'Net Interest Margin (%)')
label(ws, 70, 'Fees & Other Income (%, of assets)')
label(ws, 71, 'NIM + Fees (%)')
label(ws, 72, 'Opex (%, of assets)')
label(ws, 73, 'Credit Cost (%, after macro util.)')
label(ws, 74, 'Return on Assets (%)')
label(ws, 75, 'Return on Equity (%)')
label(ws, 76, 'Weighted-Avg Cost of Borrowing (%, point-in-time)')
co_nim   = [0.0712, 0.0870, 0.0871, 0.0851]
co_fee   = [0.0155, 0.0197, 0.0188, 0.0182]
co_nimf  = [0.0867, 0.1067, 0.1059, 0.1033]
co_opex  = [0.0328, 0.0429, 0.0431, 0.0411]
co_cc    = [0.0277, 0.0245, 0.0250, 0.0254]
co_roa   = [0.0153, 0.0232, 0.0244, 0.0237]
co_roe   = [0.0779, 0.1035, 0.1087, 0.1125]
co_wacb  = [0.0785, 0.0780, 0.0783, 0.0735]
co_yld2  = [0.1361, 0.1527, 0.1520, 0.1471]
for c, v in zip(HIST, co_yld2):  put(ws, f'{c}68', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_nim):   put(ws, f'{c}69', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_fee):   put(ws, f'{c}70', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_nimf):  put(ws, f'{c}71', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_opex):  put(ws, f'{c}72', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_cc):    put(ws, f'{c}73', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_roa):   put(ws, f'{c}74', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_roe):   put(ws, f'{c}75', v, numfmt=PCTFMT)
for c, v in zip(HIST, co_wacb):  put(ws, f'{c}76', v, numfmt=PCTFMT)
note(ws, 78, 'Source: Q4FY26 PPT p.6 "Lakshya 2026 Report Card" (yearly, CONSOLIDATED) + p.54 (WACB) + p.65 (17-quarter RoA bridge). These are LTF\'s own headline consolidated ratios on an average-assets base; the model\'s own Du Pont (Ratios tab) is standalone on average TOTAL assets and lands close. FY26A RoA 2.37% is "after" the one-time Labour-Code charge ("before" = 2.39%). Management "Lakshya 2031" targets: RoA 3.0-3.2%, RoE 16-18%, credit cost <=2.0%, book growth 20%+ CAGR, by FY31; interim 2.8% RoA "threshold" by Q4FY27.')

section(ws, 80, '6. Legacy Blended Implied Ratios (single-number cross-check)')
label(ws, 81, 'Implied Yield on Advances (%, = PL Interest Income / Avg Net Advances)')
label(ws, 82, 'Implied Cost of Funds (%, = PL Finance Costs / Avg Total Borrowings)')
label(ws, 83, 'Implied Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}81', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}16,BS!{c}16),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}11,BS!{c}11),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}83', f'={c}81-{c}82', 'formula', numfmt=PCTFMT)

###############################################################################
# PL forecast formulas (Segment Profile now exists)
###############################################################################
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}23", 'formula')
    put(ws, f'{c}7',  f"='Segment Profile'!{c}53", 'formula')
    put(ws, f'{c}13', f'={p}13*(1+{c}86)', 'formula')
    put(ws, f'{c}15', f'={c}87*BS!{p}17', 'formula')
    put(ws, f'{c}17', f'={p}17*(1+{c}88)', 'formula')
    put(ws, f'{c}19', f'={c}89*BS!{p}21', 'formula')
    put(ws, f'{c}28', f'={c}81*BS!{p}21', 'formula')
    put(ws, f'{c}30', f'={c}82*BS!{p}18', 'formula')
    put(ws, f'{c}29', f'={c}83*BS!{p}21-{c}28-{c}30', 'formula')
    put(ws, f'{c}40', f"={c}84*AVERAGE('Asset Quality'!{p}5,'Asset Quality'!{c}5)-{c}41", 'formula')
    put(ws, f'{c}41', f"='Asset Quality'!{c}47", 'formula')
    put(ws, f'{c}47', 0, 'formula')
    put(ws, f'{c}52', f'={c}85*{c}48', 'formula')
    put(ws, f'{c}53', 0, 'formula')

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
hist_gross = [61384.43, 80035.53, 95179.11, 119506.95]
for c, v in zip(HIST, hist_gross): put(ws, f'{c}5', v, kind='input', numfmt=NUMFMT0)
for c in FCST:
    put(ws, f'{c}5', f"=+BS!{c}16", 'formula', numfmt=NUMFMT0)
for c in ALLC:
    put(ws, f'{c}8', f'=1-{c}7-{c}6', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}9', f'={c}8*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}7*{c}5', 'formula')
    put(ws, f'{c}11', f'={c}6*{c}5', 'formula')
s3 = [0.0358, 0.0284, 0.0290, 0.0253, 0.0245, 0.0235, 0.0225, 0.0220]
s2 = [0.0433, 0.0308, 0.0294, 0.0199, 0.0190, 0.0185, 0.0180, 0.0180]
for c, v in zip(ALLC, s3): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(ALLC, s2): put(ws, f'{c}7', v, numfmt=PCTFMT)
note(ws, 12, 'Gross Advances (row 5) = the audited standalone AMORTISED-COST gross carrying amount [AR24 p.440 & p.516; AR25 Note 47.1 p.540; AR26 Note 48.1 p.290]: Rs 61,384 / 80,036 / 95,179 / 1,19,507 Cr FY23A-26A (excludes the shrinking FVTPL wholesale block - Rs 17,057 -> 1,772 Cr - carried on the BS memo). Stage 3 gross Rs 2,197 / 2,271 / 2,763 / 3,027 Cr; Stage 2 gross Rs 2,657 / 2,469 / 2,797 / 2,378 Cr. Model GS3% = 3.58% / 2.84% / 2.90% / 2.53%; company-reported CONSOL GS3% (EAD basis) 3.2% / 3.3% / 2.88% and NS3% 0.79% / 0.97% / 0.96%, PCR 76% / 71% / 67% [Q4FY26 PPT p.6, p.52-53] - the deck basis differs (consolidated, EAD, includes wholesale). Stage 2 % was elevated in FY23A (4.3%) on the wholesale book still seasoning and falls to ~2% as retailisation completes. FY27E-30E: modelled gradual improvement (Stage 3 2.53% -> 2.20%, Stage 2 ~1.8%) as the Prime/near-Prime Cyclops-underwritten book seasons and MFI stays in its post-deleverage "Goldilocks" phase; slippages already fell Rs 944 -> 402 Cr over FY26 quarters.')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
cov1 = [0.0208, 0.0176, 0.0117, 0.0077]
cov2 = [0.1378, 0.1709, 0.1676, 0.2167]
cov3 = [0.7935, 0.7891, 0.7298, 0.6811]
for c, v in zip(HIST, cov1): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov2): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(HIST, cov3): put(ws, f'{c}17', v, numfmt=PCTFMT)
fc_cov1 = [0.0090, 0.0100, 0.0105, 0.0110]
fc_cov2 = [0.2100, 0.2100, 0.2100, 0.2100]
fc_cov3 = [0.6800, 0.6900, 0.7000, 0.7000]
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
hist_ecl_aud = [3286.62, 3537.75, 3536.75, 3457.84]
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
note(ws, 26, 'Coverage ratios from the audited Note stage-wise ECL allowance [AR25 Note 47.1/47.2 p.540-541; AR26 Note 48.1/48.2 p.290]: total ECL Rs 3,287 / 3,538 / 3,537 / 3,458 Cr FY23A-26A; Stage 3 coverage (PCR) 79.4% / 78.9% / 73.0% / 68.1% (this is the AUDITED amortised-cost-book PCR; the deck\'s consolidated EAD-basis PCR is 76% / 71% / 67%). Stage 1 coverage FALLS from 2.08% to 0.77% FY23A-26A - partly genuine (Prime mix), partly a Q4FY26 presentational reallocation: the annual ECL-model refresh MOVED Rs 301 Cr of Stage-3 (Rs 290 Cr) + Stage-2 (Rs 11 Cr) management overlays INTO Stage 1, and subsumed Rs 125 Cr of macro-prudential provisions, with NIL net P&L impact [Q4FY26 PPT p.13]. FY24A-25A ECL still carried a Rs 975 Cr / Rs 575 Cr macro-prudential overlay for the Rural Group Loan / MFI book (Rs Nil FY26A). FY27E-30E: Stage 1 coverage rebuilt to ~0.9-1.1%, Stage 2 held ~21%, PCR held ~68-70%. Bottom-up Total ECL reproduces the audited figure to within ~1-2% (row 25).')

section(ws, 28, '3. Gross & Net NPA (Ind-AS Stage 3 basis)')
label(ws, 29, 'GNPA (Rs Cr)')
label(ws, 30, 'NNPA (Rs Cr) = GNPA - Stage 3 ECL')
label(ws, 31, 'GNPA (%, of Gross Advances)')
label(ws, 32, 'NNPA (%, of Gross Advances less Stage 3 ECL)')
label(ws, 33, 'Provision Coverage Ratio, PCR (%) = Total ECL / GNPA')
label(ws, 34, 'Memo: Company-reported CONSOL GS3 / NS3 / PCR (%)')
for c in ALLC:
    put(ws, f'{c}29', f'={c}11', 'formula')
    put(ws, f'{c}30', f'={c}29-{c}21', 'formula')
    put(ws, f'{c}31', f'=IFERROR({c}29/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}32', f'=IFERROR({c}30/({c}5-{c}21),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}22/{c}29,"n/a")', 'formula', numfmt=PCTFMT)
co_aq = {'C': '3.16 / 0.79 / 76', 'D': '3.29 / 0.97 / 71', 'E': '2.88 / 0.96 / 67'}
for c, v in co_aq.items():
    put(ws, f'{c}34', v, numfmt='General'); ws[f'{c}34'].font = f_input()

section(ws, 36, '4. ECL Provision Movement & Reconciliation to PL')
label(ws, 37, 'Opening ECL Balance (Rs Cr)')
label(ws, 38, 'Closing ECL Balance (Rs Cr, bottom-up)')
label(ws, 39, 'Impairment + Derecognition Loss per PL (Rs Cr)')
label(ws, 40, 'CHECK: Bottom-Up ECL Movement vs PL Credit Cost (gap = write-offs / recoveries / pool-sale loss)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}37', 3286.62 if c == 'B' else f'={p}22', 'input' if c == 'B' else 'formula')
    put(ws, f'{c}38', f'={c}22', 'formula')
    put(ws, f'{c}39', f'=+PL!{c}42', 'formula')
    put(ws, f'{c}40', f'=({c}38-{c}37)-{c}39', 'check', numfmt=NUMFMT0)
note(ws, 41, 'The gap (row 40) is EXPECTED, not an error - PL Credit Cost (Impairment + Derecognition loss) is the actual audited full-year charge INCLUDING large write-offs (FY25 Rs 2,395 Cr, FY26 Rs 2,456 Cr) and the P&L loss on selling pools / transferring wholesale assets to ARCs, while (Closing - Opening ECL) is only the loan-ECL stock movement. FY23A opening ECL is the audited FY22-end figure (Rs 3,286.62 Cr per the AR25 reconciliation). Independent cross-check only.')

section(ws, 43, '5. Credit Cost & Write-offs')
label(ws, 44, 'Credit Cost (%, PL Impairment+Derecognition / Average Gross Advances)')
label(ws, 45, 'Bad Debts Written Off during the year (Rs Cr)')
label(ws, 46, 'Write-off (%, of Gross Advances)')
label(ws, 47, 'FORECAST Derecognition Loss (Rs Cr, = driver rate x avg advances x share)')
wo = [None, 960.86, 2395.39, 2456.49]
for c, v in zip(HIST, wo):
    if v is not None: put(ws, f'{c}45', v, numfmt=NUMFMT0)
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}44', f'=IFERROR(PL!{c}42/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}46', f'=IFERROR({c}45/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}47', f"=0.20*PL!{c}84*AVERAGE({prev_col(c)}5,{c}5)", 'formula')
    put(ws, f'{c}45', f'={prev_col(c)}45*1.05', 'formula', numfmt=NUMFMT0)
note(ws, 48, 'Company-reported CONSOL credit cost (after macro-prudential utilisation): 2.77% / 2.45% / 2.50% / 2.54% FY23A-26A [Q4FY26 PPT p.6]. The model\'s row 44 is PL (Impairment + Derecognition loss) / average amortised-cost gross advances and runs higher (~3-4%) because (a) the denominator excludes the FVTPL book and (b) the numerator includes the pool-sale / ARC-transfer loss. FY25A/FY26A write-offs were very large (Rs 2,395 / 2,456 Cr) - the final clean-up of the legacy wholesale + stressed MFI book. FY27E-30E: PL credit cost driver (PL row 84) set 2.30% -> 1.95% of average advances toward management\'s "<=2.0%" Lakshya-2031 goal; row 47 splits out ~20% of that as the ongoing derecognition/assignment loss.')

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY - STANDALONE (RBI Scale-Based Regulation, NBFC - Upper Layer)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Reported Capital Ratios (audited; FY23A a flagged estimate)')
label(ws, 5, 'CRAR - Tier I (%, reported)')
label(ws, 6, 'CRAR - Tier II (%, reported)')
label(ws, 7, 'CRAR - Total (%, reported)', bold=True)
rep_t1 = [0.2200, 0.2102, 0.2076, 0.1760]
rep_t2 = [0.0200, 0.0182, 0.0151, 0.0074]
for c, v in zip(HIST, rep_t1): put(ws, f'{c}5', v, numfmt=PCTFMT)
for c, v in zip(HIST, rep_t2): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c in HIST:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 9, 'Reported standalone CRAR: FY24A 22.84% (Tier I 21.02%, Tier II 1.82%) [AR24 Note 51.1 p.529 / AR25 Note 49.1 p.553]; FY25A 22.27% (20.76% / 1.51%); FY26A 18.34% (17.60% / 0.74%) [AR26 Note 52.1 p.296]. FY23A is a FLAGGED ESTIMATE (~24% / Tier I ~22%) - no merged-basis CRAR was published for FY23 (the AR24 FY23 comparative in the RBI disclosure was the OLD L&T Finance Holdings holding-company standalone at 98.89%, not comparable). The investor deck\'s CONSOLIDATED CRAR reads ~25% (Q4FY23) / ~23% (Q4FY24) / ~22% (Q4FY25) / 18.34% (Q4FY26) [Q4FY26 PPT p.65, p.70]. Consolidated CRAR = standalone at Mar-26 (both 18.34%).')

section(ws, 11, '2. Derived Capital Base & Risk Weighted Assets')
label(ws, 12, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 13, 'RWA / Total Assets Multiplier (x)')
label(ws, 14, 'Risk Weighted Assets (Rs Cr, derived)')
label(ws, 15, 'Tier I Capital (Rs Cr, derived = Tier I % x RWA)')
label(ws, 16, 'Tier II Capital (Rs Cr, derived = Tier II % x RWA)')
label(ws, 17, 'Total Capital (Rs Cr, derived)', bold=True)
rwa_mult_h = [0.86, 0.88, 0.88, 0.88]
for c, v in zip(HIST, rwa_mult_h): put(ws, f'{c}13', v, numfmt=XRAT)
for c in ALLC:
    put(ws, f'{c}12', f'=+BS!{c}21', 'formula')
for c in HIST:
    put(ws, f'{c}14', f'={c}13*{c}12', 'formula')
    put(ws, f'{c}15', f'={c}5*{c}14', 'formula')
    put(ws, f'{c}16', f'={c}6*{c}14', 'formula')
    put(ws, f'{c}17', f'={c}15+{c}16', 'formula', bold=True)
note(ws, 19, 'RWA is NOT disclosed in absolute terms by LTF. It is DERIVED here as (RWA/Total-Assets multiplier) x Total Assets, with the multiplier set so the book behaves sensibly (~0.86-0.88x - a retail loan book is mostly 100% risk-weighted, but LTF carries a large low-risk-weight investment / gilt / SR book and cash, pulling the blended ratio below 1.0x). Tier I and Tier II absolute are then (reported %) x (derived RWA). This is a modelled reconstruction, not a reported number - it exists only to roll the forecast forward on a consistent basis.')

section(ws, 21, '3. Forecast Capital Roll-Forward (FY27E-30E)')
label(ws, 22, 'Modelled Annual Tier II Increment / (Run-off) (Rs Cr)')
label(ws, 23, 'RWA / Total Assets Multiplier (x, forecast)')
t2_inc = [-50, 0, 50, 50]
rwa_mult_f = [0.88, 0.88, 0.88, 0.88]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}22', v)
for c, v in zip(FCST, rwa_mult_f): put(ws, f'{c}23', v, numfmt=XRAT)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}13', f'={c}23', 'formula', numfmt=XRAT)
    put(ws, f'{c}14', f'={c}23*{c}12', 'formula')
    put(ws, f'{c}15', f'={p}15+PL!{c}57-PL!{c}71', 'formula')
    put(ws, f'{c}16', f'={p}16+{c}22', 'formula')
    put(ws, f'{c}17', f'={c}15+{c}16', 'formula', bold=True)
    put(ws, f'{c}5', f'={c}15/{c}14', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}6', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', numfmt=PCTFMT, bold=True)

section(ws, 25, '4. Capital Adequacy Ratios & Leverage')
label(ws, 26, 'CRAR - Total Capital Adequacy Ratio (%)', bold=True)
label(ws, 27, 'Tier I Ratio (%)')
label(ws, 28, 'RBI Minimum CRAR (%)')
label(ws, 29, 'Debt / Equity (x, company definition, ex-lease)')
label(ws, 30, 'Leverage (x) = Total Assets / Net Worth')
for c in ALLC:
    put(ws, f'{c}26', f'={c}7', 'formula', numfmt=PCTFMT, bold=True)
    put(ws, f'{c}27', f'={c}5', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', 0.15, 'input', numfmt=PCTFMT)
    put(ws, f'{c}29', f'=(BS!{c}11-BS!{c}30*0+ (0))/BS!{c}9', 'formula', numfmt=XRAT)
    put(ws, f'{c}30', f'=BS!{c}21/BS!{c}9', 'formula', numfmt=XRAT)
# simpler D/E: (Debt securities+Borrowings+Sub-debt) approx = BS Borrowings - lease; use BS row 11 minus a small lease amount
for c in ALLC:
    put(ws, f'{c}29', f'=BS!{c}11/BS!{c}9', 'formula', numfmt=XRAT)
note(ws, 32, 'Historical CRAR (rows 5-7) is the REPORTED figure (FY23A estimated). Rows 15-17 back into the implied capital rupees; the forecast (Section 3) then rolls Tier I forward as prior + PAT - Dividend (no equity raise signalled), Tier II with a small increment, and RWA at ~0.88x assets. Result: CRAR drifts from 18.34% (FY26A) toward ~16.3% by FY30E (Tier I ~15.9%) - even with book growth moderating from 22% to 17%, retained profit (RoE ~14-16%, 22% payout -> ~11-12% retention) does not keep pace with ~18-20% RWA growth. It stays above the RBI 15% NBFC-UL minimum (Tier I min 9%) but headroom thins to ~1.3 pts on Tier I by FY30E - a genuine constraint that likely forces an equity raise or a payout cut inside the forecast window (NOT modelled - management has offshore ratings in place and flags a possible RBI FCNR(B) tap). Debt/Equity (row 29, on BS Borrowings incl. lease) ~3.9-4.6x; company-defined D/E (ex-lease) 3.65x FY25A, 3.95x FY26A, 3.97x Q1FY27A [AR26 Note 48.9 p.293; Q1FY27 Call]. Q1FY27A CRAR ~18%.')

section(ws, 34, '5. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 35, 'Consolidated CRAR (%)')
label(ws, 36, 'Debt / Equity (x, ex-lease)')
label(ws, 37, 'Consolidated Net Worth (Rs Cr)')
label(ws, 38, 'Consolidated Book Value per Share (Rs)')
put(ws, 'B35', 0.18, numfmt=PCTFMT); put(ws, 'B36', 3.97, numfmt=XRAT)
put(ws, 'B37', 28900, numfmt=NUMFMT0); put(ws, 'B38', 115, numfmt=NUMFMT)
note(ws, 39, 'Reference only [Q1FY27 PPT p.10; Q1FY27 Call]. D/E rose 3.73x -> 3.97x in Q1FY27 to fund +27% YoY book growth while carrying ~Rs 4,200 Cr surplus liquidity. Management has ratings in place for offshore borrowing and may use RBI\'s FCNR(B) window; an equity raise is not signalled.')

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C', 'D', 'E', 'F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
BSMAP = dict(zip(DA_FCST, FCST))
def da_prev(c): return DA_ALL[DA_ALL.index(c) - 1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'RETAIL BOOK & DISBURSEMENT BUILD (Rs Cr)')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. Loan Book Roll-Forward')
label(ws, 5, 'On-Book Net Advances (Rs Cr, = BS Loans)')
label(ws, 6, 'AUM-vs-BS gap (assignment / co-lending / DA pool o/s) (Rs Cr)')
label(ws, 7, 'Managed Loan Book / AUM (Rs Cr)', bold=True)
label(ws, 8, 'Average Loan Book (Rs Cr)')
label(ws, 9, 'Loan Book Growth (%, YoY)')
label(ws, 10, 'AUM-vs-BS Gap Growth Rate (%, modelled INPUT)')
put(ws, 'B5', 117821.03)
put(ws, 'B6', 3907.0)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
gap_g = [0.10, 0.10, 0.10, 0.10]
for c, v in zip(DA_FCST, gap_g): put(ws, f'{c}10', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}5', f'=+BS!{BSMAP[c]}16', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}10)', 'formula')
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 11, 'B5 (FY26A): On-Book Net Advances Rs 1,17,821 Cr (BS Loans). B6: a ~Rs 3,900 Cr "gap" for assignment / co-lending / direct-assignment pools serviced but off-book (LTF runs modest co-lending in home loans / farm; the consolidated "book" the deck quotes is Rs 1,21,728 Cr, close to on-book + gap). FY27E-30E: on-book from the BS build; the gap grown 10%/yr. Row 7 is a memo; the P&L / BS drive off BS Net Advances.')

section(ws, 13, '2. Disbursements (memo)')
label(ws, 14, 'Retail Disbursements (Rs Cr)')
label(ws, 15, 'Disbursement Growth (%, YoY)')
label(ws, 16, 'Disbursement / Average Book (x, "velocity")')
put(ws, 'B14', 83213, numfmt=NUMFMT0)
dis_g = [0.20, 0.18, 0.17, 0.16]
for c, v in zip(DA_FCST, dis_g): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}14', f'={p}14*(1+{c}15)', 'formula', numfmt=NUMFMT0)
for c in DA_ALL:
    put(ws, f'{c}16', f'=IFERROR({c}14/{c}8,"n/a")', 'formula', numfmt=XRAT)
note(ws, 17, 'FY26A retail disbursements Rs 83,213 Cr (+39% YoY) [Q4FY26 PPT p.66]; total incl. wholesale Rs 83,226 Cr. Disbursement/average-book velocity ~0.75-0.85x (short-tenor 2W / PL / RBF cycle fast). FY27E-30E grown 16-20%/yr, roughly tracking book growth. Memo series.')

section(ws, 19, '3. Memo: Annual History (Rs Cr) - CONSOLIDATED')
ws['B20'] = 'FY22A'; ws['C20'] = 'FY23A'; ws['D20'] = 'FY24A'; ws['E20'] = 'FY25A'; ws['F20'] = 'FY26A'
for cc in ['B20', 'C20', 'D20', 'E20', 'F20']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 21, 'Retail Book (Rs Cr)')
label(ws, 22, 'Consolidated Total Book (Rs Cr)')
label(ws, 23, 'Wholesale Book (Rs Cr, run-off)')
label(ws, 24, 'Retailisation (%)')
label(ws, 25, 'Retail Disbursements (Rs Cr)')
for cc, v in zip(['B','C','D','E','F'], [45084, 61053, 80037, 95180, 119508]): put(ws, f'{cc}21', v, numfmt=NUMFMT0)
for cc, v in zip(['B','C','D','E','F'], [88341, 80893, 85565, 97762, 121728]): put(ws, f'{cc}22', v, numfmt=NUMFMT0)
for cc, v in zip(['B','C','D','E','F'], [43257, 19840, 5528, 2582, 2220]): put(ws, f'{cc}23', v, numfmt=NUMFMT0)
for cc, v in zip(['B','C','D','E','F'], [0.51, 0.75, 0.94, 0.97, 0.98]): put(ws, f'{cc}24', v, numfmt=PCTFMT)
for cc, v in zip(['C','D','E','F'], [None, 43000, 60040, 83213]):
    if v is not None: put(ws, f'{cc}25', v, numfmt=NUMFMT0)
note(ws, 26, 'Retail book 4-yr CAGR (FY22A-26A) ~28% [Q4FY26 PPT p.4]. Consolidated total book fell FY22->FY23 (Rs 88,341 -> 80,893 Cr) as the wholesale de-risking outran retail growth, then compounded ~15%/yr to Rs 1,21,728 Cr FY26A (+25% YoY). Wholesale book run down from a ~Rs 50,000 Cr peak to Rs 2,220 Cr. Retailisation 51% -> 98%. Sources: [Q4FY26 PPT p.4, p.6, p.65, p.67]; FY22A/FY23A wholesale-book & disbursement figures are approximate (deck-chart reads).')

section(ws, 28, '4. Q1FY27A Reference (quarter ended 30-Jun-2026)')
label(ws, 29, 'Retail Book (Rs Cr)')
label(ws, 30, 'Consolidated Total Book (Rs Cr)')
label(ws, 31, 'Retail Disbursements (Rs Cr)')
put(ws, 'B29', 127535, numfmt=NUMFMT0); put(ws, 'B30', 129634, numfmt=NUMFMT0); put(ws, 'B31', 23852, numfmt=NUMFMT0)
note(ws, 32, 'Q1FY27 retail book Rs 1,27,535 Cr (+28% YoY, +6% QoQ); consolidated Rs 1,29,634 Cr (+27% YoY); retail disbursements Rs 23,852 Cr (+36% YoY, -1% QoQ - management deliberately forwent Rs 1,000-1,200 Cr for asset quality). Gold Finance book ~Rs 3,800 Cr, 343 branches [Q1FY27 PPT p.10; Q1FY27 Call]. Reference only.')

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B', 'C', 'D', 'E', 'F', 'G']
QLAB = ['Q4FY25', 'Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND - CONSOLIDATED (Rs Cr) - as company-disclosed')
set_years(ws, 3, QCOLS, QLAB)
note(ws, 4, 'Source: Q4FY26 & Q1FY27 investor presentations (p.65, p.68-70) + Q1FY27 earnings-call / Bloomberg summary. CONSOLIDATED basis (the deck standard). PAT is "after exceptional items" unless noted; the Q3FY26 exceptional is the one-time New Labour Code charge (Rs 21-29 Cr).')

qd = {
 6:  ('PAT (after exceptional)', [636, 701, 735, 739, 807, 902]),
 7:  ('PAT (before exceptional)', [636, 701, 735, 760, 807, 902]),
 8:  ('Return on Assets (%, ann.)', [0.0222, 0.0237, 0.0241, 0.0231, 0.0240, 0.0248]),
 9:  ('Return on Equity (%, ann.)', [0.1013, None, None, 0.1107, 0.1171, 0.1271]),
 10: ('NIM + Fees (%)', [0.1015, 0.1022, 0.1022, 0.1041, 0.1047, 0.1047]),
 11: ('Net Interest Margin (%)', [0.0815, 0.0824, 0.0842, 0.0858, 0.0878, 0.0854]),
 12: ('Credit Cost (%, after macro util.)', [0.0254, 0.0223, 0.0241, 0.0283, 0.0264, 0.0254]),
 13: ('Retail Book (period-end)', [95180, 99816, 104607, 111990, 119508, 127535]),
 14: ('Consolidated Total Book (period-end)', [97762, 102314, 107096, 114285, 121728, 129634]),
 15: ('Retail Disbursements', [14899, None, None, 22701, 24107, 23852]),
 16: ('Consol GS3 (%)', [0.0329, None, None, 0.0302, 0.0288, None]),
 17: ('Consol NS3 (%)', [0.0097, 0.0099, 0.0100, 0.0092, 0.0096, None]),
 18: ('Consol PCR (%)', [0.71, 0.71, 0.70, 0.72, 0.67, None]),
 19: ('Consol CRAR (%)', [0.22, 0.21, 0.20, 0.19, 0.1834, 0.18]),
 20: ('Debt / Equity (x, closing, ex-lease)', [3.61, None, None, 3.78, 3.93, 3.97]),
 21: ('Consolidated Net Worth (period-end)', [25564, None, None, 27108, 27984, 28900]),
 22: ('Book Value per Share (Rs)', [102.5, None, None, 108.3, 111.7, 115.0]),
 23: ('Consol EPS (Rs, not annualised)', [2.6, None, None, 2.9, 3.2, 3.6]),
 24: ('Weighted-Avg Cost of Borrowing (%, Q)', [None, None, None, 0.0725, 0.0717, None]),
}
for r, (lab, vals) in qd.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None: continue
        if r in (8, 9, 10, 11, 12, 16, 17, 18, 19, 24):
            put(ws, f'{c}{r}', v, numfmt=PCTFMT)
        elif r == 20:
            put(ws, f'{c}{r}', v, numfmt=XRAT)
        elif r in (13, 14, 15, 21):
            put(ws, f'{c}{r}', v, numfmt=NUMFMT0)
        else:
            put(ws, f'{c}{r}', v)
ws.column_dimensions['A'].width = 46
note(ws, 26, 'The quarterly shape: PAT rose every quarter through the retailisation build (Rs 636 Cr Q4FY25 -> Rs 902 Cr Q1FY27, +42% over five quarters); RoA held ~2.2-2.5% and RoE stepped up 10.1% -> 12.7% on operating leverage. CRAR FELL 22% -> 18% over the same window as ~25% book growth + a 22% payout outpaced retained profit - the key watch item. NIM dipped to 8.54% in Q1FY27 (D/E 3.73x -> 3.97x + surplus-liquidity carry) but NIM+Fees held the 10.0-10.5% corridor.')

###############################################################################
# Ratios sheet  (Rs Mn = Rs Cr x 10 on this tab only)
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'L&T FINANCE LIMITED - RATIO ANALYSIS (STANDALONE, MERGED BASIS)')
_cmp = EXISTING_CMP if EXISTING_CMP is not None else 220
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
put(ws, 'B3', _cmp, numfmt=NUMFMT)
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab is in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected (the x10 cancels out of every ratio). '
            'CMP (B3) is a manual reference price - not in any filing; edit for a live quote. It is preserved automatically across model rebuilds. '
            'NSE: LTF / BSE: 533519.')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7: ('Interest Income', 5), 8: ('Finance Costs', 7), 9: ('Net Interest Income', 9),
         11: ('Total Income', 64), 12: ('Total Operating Expenses (ex Finance Cost & Credit Cost)', 31),
         14: ('Total Credit Cost (Impairment + Derecognition)', 42), 15: ('Profit Before Tax', 48),
         16: ('Tax', 54), 17: ('Profit After Tax (PAT)', 57)}
for r, (lab, src) in plmap.items():
    label(ws, r, lab, bold=(r == 17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+PL!{c}{src}*10', 'formula', bold=(r == 17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'=+PL!{c}21*10', 'formula')
    put(ws, f'{c}13', f'=+PL!{c}36*10', 'formula')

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
label(ws, 67, 'Total Credit Cost (Rs Mn)')
label(ws, 68, 'Credit Cost (%, of avg Gross Advances)')
label(ws, 69, 'ECL Allowance / Gross Advances (%)')
for c in ALLC:
    put(ws, f'{c}64', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f"=+'Asset Quality'!{c}32", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f"=+'Asset Quality'!{c}33", 'formula', numfmt=PCTFMT)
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
    put(ws, f'{c}72', f"=+'Segment Profile'!{c}81", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f"=+'Segment Profile'!{c}82", 'formula', numfmt=PCTFMT)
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
    put(ws, f'{c}80', f"=+PL!{c}33", 'formula', numfmt=PCTFMT)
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
    put(ws, f'{c}104', f'=+PL!{c}70', 'formula')
    put(ws, f'{c}105', f'=IF(ISNUMBER($B$3),{c}104/$B$3,"n.m.")', 'formula', numfmt=PCTFMT)
note(ws, 106, 'CMP (B3) is a manual reference price - not in any source filing. Enter a live quote for PE / P-BV / P-ABV / Dividend-Yield to populate. FY23A ROAA/ROAE use PAT / closing balance; FY24A onward use average-of-two-periods. These ROAA/ROAE are STANDALONE on average total assets - the company headlines a CONSOLIDATED RoA (2.37% FY26A) / RoE (11.25% FY26A) on an average-assets base; both are shown (Executive Summary + Segment Profile Section 5). Standalone ROAE runs a touch above consolidated RoE because standalone PAT > consolidated PAT.')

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
    put(ws, f'{c}115', f'=+PL!{c}47*10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}116', f'={c}111+{c}112-{c}113-{c}114+{c}115', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}117', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}118', f'={c}116-{c}117', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}119', f'={base}/{basenw}', 'formula', numfmt=XRAT)
    put(ws, f'{c}120', f'={c}118*{c}119', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 122, 'All Du Pont lines on AVERAGE TOTAL ASSETS. This model\'s standalone ROAA (row 118) should land ~2.3-2.5% for FY24A-26A, close to the company\'s consolidated RoA (2.32% / 2.44% / 2.37%). ROAE (row 120) ~10-12%. The FY23A column is distorted (ROAA low, PBT margin carries the Rs 456 Cr merger deferred-tax credit in tax, and the +Rs 171 Cr exceptional gain in row 115).')

section(ws, 124, 'Reference - Management Commentary & Guidance (Q1FY27 Call, 13-Jul-2026 + "Lakshya 2031")')
label(ws, 125, 'Book Growth')
label(ws, 126, 'RoA / RoE')
label(ws, 127, 'Credit Cost')
label(ws, 128, 'NIM + Fees / Cost of Funds')
label(ws, 129, 'Capital')
label(ws, 130, 'Strategy / AI')
ref = {125: 'Lakshya 2031 goal: 20%+ book-growth CAGR through FY31. Q1FY27A actual +27% YoY (retail +28% to Rs 1,27,535 Cr). Deliberately forwent Rs 1,000-1,200 Cr Q1FY27 disbursements for asset quality.',
       126: 'Lakshya 2031: RoA 3.0-3.2%, RoE 16-18% by FY31 (FY26A 2.37% / 11.25%). Interim: 2.8% RoA "threshold" committed by Q4FY27. Q1FY27A RoA 2.48%, RoE 12.71%.',
       127: 'Guide credit cost DOWN to <=2.0% over the Lakshya period (from ~2.5% FY26A). Slippages already fell Rs 944 -> 402 Cr over FY26 quarters. MFI in a post-deleverage "Goldilocks" phase; started CGFMU/CGTMSE guarantee-scheme cover on select RBF/SME pools.',
       128: 'NIM+Fee corridor held 10.0-10.5% (Q1FY27A 10.47%). NIM 8.54% Q1FY27 (-24 bp QoQ on D/E 3.73x->3.97x + Rs 4,200 Cr surplus-liquidity carry). Cost of funds FY26 7.35% -> FY27 7.35-7.40% (+4-5 bp; +5-7 bp in Q2). Levers: accelerate gold / Micro-LAP / PL, variable-rate mortgages.',
       129: 'D/E rose to 3.97x (Q1FY27A) to fund growth; CRAR ~18%. Ratings obtained for offshore mobilisation ("not the opportune time"); may use RBI FCNR(B) window. No equity raise signalled - a genuine late-forecast constraint.',
       130: 'Cyclops (AI underwriting) live in 2W/Farm/SME/PL; RBF roll-out completes within FY27. Nostradamus (portfolio) for RBF/SME/Farm in FY27. Gold Finance +500 branches FY27 (~1.4/day). Building a payments business for fee diversification. Private cloud / GPU capex; headcount efficiency "visible in FY29/FY30".'}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General'); ws[f'B{r}'].font = f_input()
ws.column_dimensions['B'].width = 34
note(ws, 132, 'LTF holds quarterly earnings calls and gives explicit multi-year quantitative guidance ("Lakshya 2026" concluded FY26; "Lakshya 2031" is the FY27-FY31 plan). The FY27E-30E drivers in this model are calibrated to that guidance PLUS LTF\'s own FY24A-26A ratio history; each is flagged as a modelled judgement on its tab. This model\'s own output (Executive Summary): book growth 22% -> 17%, blended yield ~15.7% -> 15.2%, credit cost 2.45% easing to 2.00%, standalone ROA ~2.6% rising toward ~2.7%, ROE ~13.5% rising toward ~16%, CRAR drifting 18.3% -> ~16.3% by FY30E - broadly consistent with the "2.8% RoA by Q4FY27 / 3.0-3.2% by FY31" trajectory but deliberately a touch below management ambition on the RoA ramp, and flagging that Tier-I headroom thins to ~1.3 pts by FY30E (equity raise / payout cut not modelled).')

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'L&T FINANCE LIMITED - STANDALONE (MERGED BASIS) FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built standalone financial model for L&T Finance Limited (NSE: LTF / BSE: 533519), '
            'mirroring the structure and methodology of the companion Northern Arc Capital, Manappuram Finance and '
            'Muthoot Finance models. Built 05-Sep-2026 from the FY2024-FY2026 Integrated Annual Reports (standalone '
            'Ind-AS, post-merger "merged" basis), the Q1FY26-Q1FY27 quarterly results + investor presentations, and '
            'the Q1FY27 earnings-call summary - all local source PDFs. See LTF_Financial_Data_Extract.md for full '
            'sourcing. All tabs in Rs Crore except Ratios (Rs Million). Primary basis = STANDALONE (the operating '
            'lender post the FY24 merger of L&T Finance Holdings + L&T Finance + L&T Infra Credit + L&T MF Trustee); '
            'CONSOLIDATED is a memo (~4% below standalone).')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Strategic Snapshot (source: AR26 + Q4FY26 / Q1FY27 PPT + Q1FY27 Call)')
ws['B6'] = 'Current Status (FY26A / Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 40
guid = {
 7:  ('Business', 'Diversified RETAIL NBFC-Upper Layer, L&T group (~66% parent). Rural (JLG microfinance, farm equipment, 2W) + Urban (personal loans, home loans/LAP, SME) + Gold Finance (acq. Jun-25). Retailisation 98%. Top-10 retail NBFC; MSCI Global Standard Index (Feb-26).'),
 8:  ('Credit Rating', 'Domestic "AAA" long-term from CRISIL, ICRA, CARE and India Ratings; "A1+" short-term. No offshore rating drawn yet.'),
 9:  ('Loan Book', 'Standalone Loans Rs 1,17,821 Cr FY26A (+25.6%); consolidated total book Rs 1,21,728 Cr (+25%); retail Rs 1,19,508 Cr (+26%). Wholesale (infra + real-estate) run down to Rs 2,220 Cr. Q1FY27 consol book Rs 1,29,634 Cr (+27% YoY).'),
 10: ('Profitability (FY26A)', 'Standalone PAT Rs 3,100 Cr (+18%); consolidated PAT Rs 2,981 Cr (Rs 3,003 Cr pre one-time Labour-Code charge). Consol RoA 2.37% / RoE 11.25%. Cost-to-Income ~40%. NIM+Fees 10.33% (corridor 10.0-10.5%).'),
 11: ('Asset Quality', 'Audited standalone GS3 2.53% / NS3 ~0.8% Mar-26 (amortised-cost book); company-reported CONSOL GS3 2.88% / NS3 0.96% / PCR 67% (EAD basis). Slippages falling (Rs 944 -> 402 Cr over FY26). Q4FY26 ECL-model refresh moved Rs 301 Cr overlays Stage 3/2 -> Stage 1, nil P&L impact.'),
 12: ('Capital', 'Standalone CRAR 18.34% Mar-26 (Tier I 17.60%) vs 15% minimum, DOWN from ~22-23% FY24-25 on 25%+ book growth + a ~22% payout + Tier-II run-off; consolidated CRAR also 18.34%. Debt/Equity 3.95x FY26A, 3.97x Q1FY27A. No equity raise signalled.'),
 13: ('Dividend', 'Rs 2.75/share FY26A (final, recommended - Rs 688.71 Cr); ~22% payout of standalone PAT. Steady payer (Rs 2.00 -> 2.75 over FY23A-26A).'),
 14: ('Guidance ("Lakshya 2031")', 'Book growth 20%+ CAGR; credit cost <=2.0%; RoA 3.0-3.2% & RoE 16-18% by FY31; interim 2.8% RoA "threshold" by Q4FY27. Cost of funds FY27 7.35-7.40%. Gold Finance +500 branches FY27. AI stack (Cyclops / Nostradamus) rolling to all products.'),
 15: ('Merger note', 'FY24 amalgamation of L&T Finance Holdings + L&T Finance + L&T Infra Credit + L&T MF Trustee (appointed 01-Apr-2023); holdco renamed "L&T Finance Limited"; fresh RBI CoR 29-Apr-2024. FY23A P&L/BS are the restated merged comparative; FY23A CRAR is a flagged estimate.'),
}
for r, (k, v) in guid.items():
    label(ws, r, k); ws[f'B{r}'] = v; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19: ('Total Income (Rs Cr)', 'PL', 64), 20: ('PPOP (Rs Cr)', 'PL', 36), 21: ('PAT - standalone (Rs Cr)', 'PL', 57),
          22: ('Net Worth (Rs Cr)', 'BS', 9), 23: ('Total Assets (Rs Cr)', 'BS', 21), 24: ('Net Advances (Rs Cr)', 'BS', 16)}
for r, (lab, sh, src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 25, 'Consol Book (FY23A-26A, deck) / Managed AUM (FY27E+, Rs Cr)')
label(ws, 26, 'ROAE / ROE (%, standalone)')
label(ws, 27, 'ROAA / ROA (%, standalone, on avg total assets)')
label(ws, 28, 'NIM (%, of avg IEA)')
label(ws, 29, 'Gross Stage 3 (%, audited amortised-cost book)')
label(ws, 30, 'CRAR (%)')
label(ws, 31, 'EPS (Rs, standalone)', bold=True)
DA_BACK = dict(zip(FCST, ['C', 'D', 'E', 'F']))
for c, v in zip(['B', 'C', 'D'], [80893, 85565, 97762]):
    put(ws, f'{c}25', v, numfmt=NUMFMT0)
for c in ALLC:
    if c == 'E':
        put(ws, f'{c}25', "='Disbursement-AUM'!F22", 'formula', numfmt=NUMFMT0)
    elif c in FCST:
        put(ws, f'{c}25', f"='Disbursement-AUM'!{DA_BACK[c]}7", 'formula', numfmt=NUMFMT0)
    put(ws, f'{c}26', f'=+Ratios!{c}103', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=+Ratios!{c}102', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f'=+Ratios!{c}75', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Capital Adequacy'!{c}7", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=+Ratios!{c}95', 'formula', bold=True)

section(ws, 33, '3. Tab Map')
tabmap = {
 34: ('Ratios', 'Full ratio suite (Rs Mn) - P&L/BS, growth matrices, asset quality, yields/margins, valuation table (enter CMP), Du Pont, management-commentary block.'),
 35: ('Segment Profile', 'Product-mix memo + blended-yield build + instrument cost-of-funds build - the LIVE drivers behind PL Interest Income / Finance Costs for FY27E-30E. (LTF reports a single Ind-AS 108 segment - no segment P&L.)'),
 36: ('PL', 'Full standalone (merged-basis) Ind-AS P&L, FY23A-26A audited + FY27E-30E forecast, every line individually driven; credit cost = Impairment + Derecognition loss; dividend & per-share blocks; consolidated-PAT memo.'),
 37: ('BS', 'Standalone balance sheet with Cash & Bank as the balancing item (CHECK = 0.00 every forecast year) + amortised-cost-vs-FVTPL loan memo + borrowing-mix / credit-rating memos.'),
 38: ('Disbursement-AUM', 'On-book + managed-book roll-forward, disbursement memo, 5-year consolidated history (retail / wholesale / retailisation), Q1FY27 reference.'),
 39: ('Quarterly', 'Q4FY25-Q1FY27 company-disclosed CONSOLIDATED quarterly trend - PAT, RoA/RoE, NIM+Fees, GS3/NS3/PCR, CRAR, D/E.'),
 40: ('Asset Quality', 'Standalone Ind-AS Stage 1/2/3 ECL build anchored to the audited amortised-cost-book disclosure; GNPA/NNPA/PCR; ECL-model-refresh & write-off memo; bottom-up-vs-PL cross-check; company-reported consol memo.'),
 41: ('Capital Adequacy', 'Reported CRAR (FY24-26 audited, FY23 flagged estimate) + derived Tier I / Tier II / RWA reconstruction + forecast roll-forward. RWA is not disclosed - it is modelled.'),
}
for r, (lab, desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}'); ws.row_dimensions[r].height = 30

note(ws, 43, 'Model built from local source PDFs only. FY23A-FY26A are hardcoded audited standalone (merged-basis) actuals - every BS column ties to reported Total Assets to the rupee; BS CHECK = 0.00 for all forecast years. Every FY27E-FY30E driver is either (a) calibrated to LTF\'s own FY24A-26A ratio history or (b) a clearly-flagged modelled judgement against LTF\'s explicit "Lakshya 2031" guidance. KEY JUDGEMENT FLAGS: (1) THE 2024 MERGER - FY23A-FY26A are all on the restated "merged" standalone basis (the operating lender); FY23A CRAR is a flagged ~24% estimate (no merged-basis figure was published). (2) CONSOLIDATED vs STANDALONE - the model is standalone; the investor decks headline consolidated (RoA 2.37%, RoE 11.25%, GS3 2.88% FY26A), which runs ~4% below standalone PAT - both are shown. (3) CREDIT COST - the model combines Impairment + the "net loss on derecognition" (pool-sale / ARC-transfer loss) into one credit-cost line; on the amortised-cost base this runs ~3-4% vs the company\'s ~2.5% consolidated figure - the forecast eases it toward management\'s "<=2.0%" goal. (4) CAPITAL - CRAR fell from ~23% (FY24) to 18.3% (FY26) on 25%+ growth + a 22% payout; the forecast drifts it to ~16.3% by FY30E (Tier I ~15.9%, ~1.3 pt headroom over the 9% Tier-I minimum) - an equity raise or payout cut inside the window is a real, unmodelled risk. (5) RWA is NOT disclosed - it is a modelled reconstruction. Open once in real Excel to confirm a clean recalculation before external use.')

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

