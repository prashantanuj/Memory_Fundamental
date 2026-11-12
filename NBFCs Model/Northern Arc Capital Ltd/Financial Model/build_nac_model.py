# -*- coding: utf-8 -*-
"""
Builds Northern Arc Capital Limited - New Financial Model.xlsx
Mirrors the structure/mechanics of "Sammaan Capital - New Financial Model.xlsx"
(9 tabs: Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM,
Quarterly, Asset Quality, Capital Adequacy), adapted to NAC's actual disclosure
set (real data in NAC_Financial_Data_Extract.md).
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.marker import Marker
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.chart.text import RichText
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.drawing.text import RichTextProperties, Paragraph, ParagraphProperties, CharacterProperties, Font as DrawFont

# Chart styling constants - matched to the reference model ("Equitas Small Finance Bank -
# Model.xlsm", tab "Story in Chart"), extracted directly from that file's chart XML/theme
# (accent1/accent2 colors, Calibri 9pt bold text, no chart titles, light-gray axis/border,
# circle-marker smoothed lines, data labels shown) so our charts render the same way.
CHART_FONT = "Calibri"
CLR_BAR = "E7746B"        # theme accent1 - bar series
CLR_LINE2 = "CFB29C"      # theme accent2 - 2nd series (line paired with a bar, or 2nd line)
CLR_TXT_LABEL = "404040"  # data label text (tx1, lighter 25%)
CLR_TXT_AXIS = "595959"   # axis/legend text (tx1, lighter 35%)
CLR_GRID = "D9D9D9"       # axis line / chart border (tx1, lighter 85%)
STACK_COLORS = ["E7746B", "9982B4", "A9C571", "CFB29C"]  # accent1/5/6/2 - for the 4-segment stacked chart

def _txpr(size=900, bold=True, color=CLR_TXT_AXIS):
    cp = CharacterProperties(sz=size, b=bold, solidFill=color, latin=DrawFont(typeface=CHART_FONT))
    pp = ParagraphProperties(defRPr=cp)
    return RichText(bodyPr=RichTextProperties(), p=[Paragraph(pPr=pp, endParaRPr=cp)])

def _style_axis(ax, line_visible, tick_out=False, axpos=None):
    ax.majorTickMark = "out" if tick_out else "none"
    ax.minorTickMark = "none"
    ax.majorGridlines = None   # reference model has NO gridlines on any chart - match exactly
    ax.delete = False          # openpyxl defaults this to None, which some renderers treat as "hide
                                # this axis" - explicit False is required or the FY labels don't show
    ax.tickLblPos = "nextTo"   # ditto: None here can suppress tick labels; reference file's own XML
                                # has this explicitly set on every axis
    if axpos:
        ax.axPos = axpos       # openpyxl defaults EVERY axis (including the category/x-axis) to "l"
                                # (left) - the x-axis must be explicitly "b" (bottom) or the Financial
                                # Year labels render in the wrong place / don't show at all
    ax.txPr = _txpr()
    if line_visible:
        ax.spPr = GraphicalProperties(ln=LineProperties(solidFill=CLR_GRID, w=9525))
    else:
        ax.spPr = GraphicalProperties(ln=LineProperties(noFill=True))

def _set_str_categories(chart, ws):
    # openpyxl's chart.set_categories() always wraps the reference as a NumRef, even when the
    # referenced cells are text (our FY23A/FY24A/... year labels) - build the AxDataSource as a
    # StrRef explicitly instead, matching how the reference model's own charts store categories.
    ref = str(_cats(ws))
    cat = AxDataSource(strRef=StrRef(f=ref))
    for s in chart.series:
        s.cat = cat

def _style_dlbls(series, pos, numfmt='0.0'):
    dl = DataLabelList()
    dl.showVal = True
    dl.showLegendKey = False
    dl.showCatName = False
    dl.showSerName = False
    dl.showPercent = False
    dl.dLblPos = pos
    dl.numFmt = numfmt
    dl.txPr = _txpr(color=CLR_TXT_LABEL)
    series.dLbls = dl

def _style_bar_series(series, numfmt='0.0'):
    series.graphicalProperties = GraphicalProperties(solidFill=CLR_BAR)
    series.graphicalProperties.line.noFill = True
    _style_dlbls(series, "inBase", numfmt)

def _style_line_series(series, color, numfmt='0.0%'):
    gp = GraphicalProperties()
    gp.line = LineProperties(solidFill=color, w=28575, cap="rnd")
    series.graphicalProperties = gp
    series.marker = Marker(symbol="circle", size=5)
    series.marker.graphicalProperties = GraphicalProperties(solidFill=color, ln=LineProperties(solidFill=color, w=9525))
    series.smooth = True
    _style_dlbls(series, "t", numfmt)

def _style_chart_frame(ch):
    ch.title = None
    ch.graphical_properties = GraphicalProperties(solidFill="FFFFFF", ln=LineProperties(solidFill=CLR_GRID, w=9525))
    ch.plot_area.graphicalProperties = GraphicalProperties(noFill=True, ln=LineProperties(noFill=True))
    ch.legend.position = "b"
    ch.legend.overlay = False
    ch.legend.graphicalProperties = GraphicalProperties(noFill=True, ln=LineProperties(noFill=True))
    ch.legend.txPr = _txpr()
    if hasattr(ch, 'gapWidth'):
        ch.gapWidth = 219
    ch.height, ch.width = 8, 16

OUTFILE = "Northern Arc Capital - New Financial Model.xlsx"

# This script rebuilds the ENTIRE workbook from scratch on every run (safer than
# incrementally editing a formula-heavy file - see MEMORY.md). That means any
# manual edit made directly in Excel (e.g. typing a live CMP into Ratios!B3)
# would otherwise be silently wiped out on the next rebuild. To prevent that,
# read the CMP back out of the existing file (if one exists and it's a real
# number, not the "n/a" placeholder) and carry it forward automatically.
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

# ---------- styling helpers (matches Sammaan reference model conventions) ----------
NAVY = "1F4E78"
BLUE_INPUT = "0000FF"
RED_CHECK = "C00000"
NUMFMT = '#,##0.00;(#,##0.00);"-"'
NUMFMT0 = '#,##0;(#,##0);"-"'
PCTFMT = '0.00%'

def f_title():
    return Font(name="Arial", size=14, bold=True, color=NAVY)
def f_section():
    return Font(name="Arial", size=12, bold=True, color=NAVY)
def f_yearhdr():
    return Font(name="Arial", size=10, bold=True, color="FFFFFF")
def f_input():
    return Font(name="Arial", size=10, bold=False, color=BLUE_INPUT)
def f_formula(bold=False):
    return Font(name="Arial", size=10, bold=bold, color="000000")
def f_check():
    return Font(name="Arial", size=10, bold=True, color=RED_CHECK)
def f_note():
    return Font(name="Arial", size=9, italic=True, color="595959")
fill_hdr = PatternFill("solid", fgColor=NAVY)

def new_sheet(name):
    ws = wb.create_sheet(name)
    ws.column_dimensions['A'].width = 46
    return ws

def set_title(ws, text):
    ws['A1'] = text
    ws['A1'].font = f_title()

def set_years(ws, row, cols, labels):
    for c, lab in zip(cols, labels):
        cell = ws[f'{c}{row}']
        cell.value = lab
        cell.font = f_yearhdr()
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal='center')
        ws.column_dimensions[c].width = 13

def section(ws, row, text):
    ws[f'A{row}'] = text
    ws[f'A{row}'].font = f_section()

def label(ws, row, text, bold=False):
    ws[f'A{row}'] = text
    ws[f'A{row}'].font = f_formula(bold=bold)

def note(ws, row, text):
    ws[f'A{row}'] = text
    ws[f'A{row}'].font = f_note()
    ws.row_dimensions[row].height = None

def put(ws, cell, value, kind='input', numfmt=NUMFMT, bold=False):
    c = ws[cell]
    c.value = value
    if kind == 'input':
        c.font = f_input()
    elif kind == 'formula':
        c.font = f_formula(bold=bold)
    elif kind == 'check':
        c.font = f_check()
    c.number_format = numfmt

# Column maps
HIST = ['B','C','D','E']                # FY23A FY24A FY25A FY26A
FCST = ['F','G','H','I']                # FY27E..FY30E (FY31E removed per user request)
ALLC = HIST + FCST
YH = ['FY23A','FY24A','FY25A','FY26A']
YF = ['FY27E','FY28E','FY29E','FY30E']
YALL = YH + YF

def prev_col(c):
    i = ALLC.index(c)
    if i == 0:
        return c   # no real prior column (FY23A) - callers use this as a safe self-reference fallback (e.g. AVERAGE(B,B)=B), never wraps to the last column
    return ALLC[i-1]

###############################################################################
# PL sheet
###############################################################################
ws = new_sheet('PL')
set_title(ws, 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
set_years(ws, 3, ALLC, YALL)
note(ws, 2, 'Line-item SEQUENCE follows the same operating flow as the Quarterly tab (Interest Income -> Interest Expense -> NII -> Fee & Other Income -> Net Revenue -> Opex -> PPOP -> Credit Cost -> PBT -> Tax -> PAT), with every detailed audited sub-line retained (reordered 25-Aug-2026 per user request - previously grouped as "Revenue from Operations" then "Expenses" in filing order, which buried Finance Costs after all the income lines).')

section(ws, 4, '1. Interest Income & Expense')
label(ws, 5, 'Interest Income')
label(ws, 6, 'Interest Income Growth (%, YoY)')
label(ws, 7, 'Finance Costs')
label(ws, 8, 'Finance Costs Growth (%, YoY)')
label(ws, 9, 'Net Interest Income (NII)', bold=True)
label(ws, 10, 'NII Growth (%, YoY)')

section(ws, 12, '2. Non-Interest & Other Income')
label(ws, 13, 'Fee and Commission Income')
label(ws, 14, 'Fee & Commission Income Rate (%, of PRIOR-period Total Income) - drives row 13')
label(ws, 15, 'Net Gain on Fair Value Changes')
label(ws, 16, 'Net Gain on Fair Value Changes Growth (%, p.a.) - drives row 15')
label(ws, 17, 'Net Gain on Derecognition of Financial Instruments (Securitisation/Assignment)')
label(ws, 18, 'Net Gain on Derecognition Rate (%, of Average Total AUM) - drives row 17')
label(ws, 19, 'Other Income')
label(ws, 20, 'Other Income Rate (%, of PRIOR-period Total Assets) - drives row 19')
label(ws, 21, 'Non-Interest & Other Income (Total)', bold=True)
label(ws, 22, 'Non-Interest & Other Income Growth (%, YoY)')

label(ws, 24, 'Net Revenue (= Net Interest Income + Non-Interest & Other Income)', bold=True)
label(ws, 25, 'Net Revenue Growth (%, YoY)')

section(ws, 27, '3. Operating Expenses')
label(ws, 28, 'Employee Benefits Expense')
label(ws, 29, 'Fees and Commission Expense (partner/DSA origination commissions)')
label(ws, 30, 'Depreciation and Amortisation')
label(ws, 31, 'Other Expenses')
label(ws, 32, 'Total Operating Expenses', bold=True)
label(ws, 33, 'Total Operating Expenses Growth (%, YoY)')
label(ws, 34, 'Cost to Income Ratio (%) = Total Opex / NII')
label(ws, 35, 'Cost to Average Assets Ratio (%) = Total Opex / Average Total Assets')

label(ws, 37, 'Pre-Provisioning Operating Profit (PPOP)', bold=True)
label(ws, 38, 'PPOP Growth (%, YoY)')

label(ws, 40, 'Provisions & Contingencies (Impairment on Financial Instruments / Credit Cost)')
label(ws, 41, 'Provisions & Contingencies Growth (%, YoY)')
label(ws, 42, 'Credit Cost (%) = Provisions & Contingencies / Average Gross Advances')

label(ws, 44, 'Profit Before Tax (PBT)', bold=True)
label(ws, 45, 'PBT Growth (%, YoY)')

section(ws, 47, 'Tax')
label(ws, 48, 'Current Tax')
label(ws, 49, 'Tax related to Earlier Years')
label(ws, 50, 'Deferred Tax')
label(ws, 51, 'Total Tax Expense', bold=True)
label(ws, 52, 'Total Tax Growth (%, YoY)')

label(ws, 54, 'Profit After Tax (PAT)', bold=True)
label(ws, 55, 'yoy PAT growth (%)')

# historical actuals [AR24/25/26, Standalone Statement of P&L] - written into their new row positions
hist_ii   = [1122.55, 1699.34, 2181.74, 2432.22]
hist_fc   = [556.91, 725.86, 822.86, 885.68]
hist_fee  = [56.28, 42.44, 46.76, 55.88]
hist_fv   = [53.27, 39.45, 14.40, 12.34]
hist_der  = [20.34, 47.43, 41.23, 133.86]
hist_oi   = [5.43, 15.66, 12.40, 9.54]
hist_emp  = [109.57, 179.61, 203.85, 238.58]
hist_fce  = [159.48, 317.14, 329.41, 368.20]
hist_dep  = [10.26, 14.67, 15.31, 16.70]
hist_oe   = [79.66, 108.47, 104.83, 152.30]
hist_imp  = [38.94, 123.14, 378.53, 412.39]
hist_ct   = [94.87, 101.89, 161.70, 133.55]
hist_tey  = [0, 0, -10.06, -3.48]
hist_dt   = [-17.18, -6.64, -52.54, 10.77]
for c, v in zip(HIST, hist_ii): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_fc): put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_fee): put(ws, f'{c}13', v)
for c, v in zip(HIST, hist_fv): put(ws, f'{c}15', v)
for c, v in zip(HIST, hist_der): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_oi): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_emp): put(ws, f'{c}28', v)
for c, v in zip(HIST, hist_fce): put(ws, f'{c}29', v)
for c, v in zip(HIST, hist_dep): put(ws, f'{c}30', v)
for c, v in zip(HIST, hist_oe): put(ws, f'{c}31', v)
for c, v in zip(HIST, hist_imp): put(ws, f'{c}40', v)
for c, v in zip(HIST, hist_ct): put(ws, f'{c}48', v)
for c, v in zip(HIST, hist_tey): put(ws, f'{c}49', v)
for c, v in zip(HIST, hist_dt): put(ws, f'{c}50', v)

for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}9', f'={c}5-{c}7', 'formula', bold=True)
    put(ws, f'{c}21', f'={c}13+{c}15+{c}17+{c}19', 'formula', bold=True)
    put(ws, f'{c}24', f'={c}9+{c}21', 'formula', bold=True)
    put(ws, f'{c}32', f'=SUM({c}28:{c}31)', 'formula', bold=True)
    put(ws, f'{c}37', f'={c}24-{c}32', 'formula', bold=True)
    put(ws, f'{c}44', f'={c}37-{c}40', 'formula', bold=True)
    put(ws, f'{c}51', f'=SUM({c}48:{c}50)', 'formula', bold=True)
    put(ws, f'{c}54', f'={c}44-{c}51', 'formula', bold=True)
    # YoY growth rows - every major line item, same convention as PAT's own growth row
    put(ws, f'{c}6',  f'=IFERROR({c}5/{p}5-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}8',  f'=IFERROR({c}7/{p}7-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}10', f'=IFERROR({c}9/{p}9-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'=IFERROR({c}21/{p}21-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}25', f'=IFERROR({c}24/{p}24-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}33', f'=IFERROR({c}32/{p}32-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}38', f'=IFERROR({c}37/{p}37-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}41', f'=IFERROR({c}40/{p}40-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}45', f'=IFERROR({c}44/{p}44-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}52', f'=IFERROR({c}51/{p}51-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}55', f'=IFERROR({c}54/{p}54-1,"n/m")', 'formula', numfmt=PCTFMT)
    # Two ratio rows requested 26-Aug-2026
    put(ws, f'{c}34', f'=IFERROR({c}32/{c}9,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}35', f'=IFERROR({c}32/AVERAGE(BS!{p}21,BS!{c}21),"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)

# Historical (FY24A-26A) implied rates for the 4 non-interest-income assumption rows - OUTPUT, not input
# (FY23A/col B left blank throughout - no FY22A base anywhere in this model to compute a first-year rate against)
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}14', f'=IFERROR({c}13/{p}60,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'=IFERROR({c}15/{p}15-1,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}18', f"=IFERROR({c}17/AVERAGE('Segment Profile'!{p}9,'Segment Profile'!{c}9),\"n/a\")", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}20', f'=IFERROR({c}19/BS!{p}21,"n/a")', 'formula', numfmt=PCTFMT)

note(ws, 57, 'Source: FY23A-FY26A audited Standalone Ind-AS P&L [AR24 p.95; AR25 p.153; AR26 p.197]. Board has not recommended dividend in any of FY24/FY25/FY26 (Nil). No independent segment-level P&L is disclosed anywhere - NAC reports one reportable segment under Ind AS 108 (AR26 Standalone Note 45); all segment colour lives on the Segment Profile tab as non-GAAP AUM/asset-quality MIS data only. FY27E-30E: every expense/income sub-line is individually driven, and each assumption sits directly below the line item it drives (rows 14/16/18/20, all moved here from the old central Assumptions/Segment Profile locations on 26-Aug-2026 per user request). FY24A-26A columns (C-E) on rows 14/16/18/20 show the historical IMPLIED rate as a computed OUTPUT (same base as the FY27E-30E INPUT uses) - not an input, just showing what the actual ratio was; FY23A/col B is blank since no FY22A base exists anywhere in this model. Every major line item now carries its own YoY growth row directly below it, matching the convention already used for PAT. Cost to Income (row 34), Cost to Average Assets (row 35) and Credit Cost (row 42) are model-computed OUTPUT ratios, not inputs - Credit Cost links directly to the already-verified \'Asset Quality\'!row41 (Impairment / Average Gross Advances) rather than recomputing it, so it is guaranteed to stay consistent with that tab.')

section(ws, 59, 'Memo: Audited Gross Totals (before netting Finance Costs) & Cost-to-Income')
label(ws, 60, 'Total Revenue from Operations (memo)')
label(ws, 61, 'Total Income (memo, audited Ind-AS gross figure)')
label(ws, 62, 'Cost-to-Income Ratio (%, model-computed) = Total Opex / NII')
for c in ALLC:
    put(ws, f'{c}60', f'={c}5+{c}13+{c}15+{c}17', 'formula')
    put(ws, f'{c}61', f'={c}60+{c}19', 'formula')
    put(ws, f'{c}62', f'=IFERROR({c}32/{c}9,"n/m")', 'formula', numfmt=PCTFMT)
note(ws, 63, "Note: rows 60-61 reproduce the audited Ind-AS \"Total Revenue from Operations\" / \"Total Income\" lines (gross, BEFORE deducting Finance Costs) for direct cross-check against the filed accounts - these are no longer the primary flow of this tab (Net Revenue, row 24, is - it nets Finance Costs into NII first, matching both the Quarterly tab's structure and NAC's own Board's Report convention that \"Net interest income\" = Total income minus Finance costs; see NAC_Financial_Data_Extract.md Section 1a footnote). Row 62 duplicates row 34 (same formula) - kept here too since this memo section already carried it before row 34 was added, and it directly supports this section's own cross-check note below. Company-reported Cost-to-Income (PPT/Dupont definition, Section 6/8 of the data extract) differs from the model-computed figure because the PPT metric appears to net \"Fees and commission expense\" against revenue rather than treat it as opex - not reconciled here; both are shown on the Ratios tab side by side, flagged as distinct definitions rather than forced to tie.")

section(ws, 65, 'Dividend Data (FY2023A-26A; Nil - company filing)')
label(ws, 66, 'Equity Dividend Paid (Rs Cr)')
label(ws, 67, 'Payout Ratio (%, of PAT)')
for c in ALLC:
    put(ws, f'{c}66', 0 if c in HIST else '=0', 'input' if c in HIST else 'formula')
    put(ws, f'{c}67', f'=IFERROR({c}66/{c}54,"n/m")', 'formula', numfmt=PCTFMT)
note(ws, 68, 'Board did not recommend any dividend in FY24/FY25/FY26 (identically worded in each Annual Report); FY23A also Nil per the same disclosure convention. FY27E-30E modeled at 0% payout, consistent with the stated retention-for-growth policy - a judgement call carried forward, not a certainty; revisit if the company initiates a dividend.')

section(ws, 70, 'Per-Share Data (linked from BS)')
label(ws, 71, 'Shares Outstanding (Cr)')
label(ws, 72, 'EPS (Rs)')
for c in ALLC:
    put(ws, f'{c}71', f'=+BS!{c}7', 'formula')
    put(ws, f'{c}72', f'={c}54/{c}71', 'formula')

section(ws, 74, 'Assumptions - P&L Drivers (FY2027E-30E)')
label(ws, 75, 'Fee & Commission Expense (%, of Average Total AUM)')
label(ws, 76, 'Employee Benefits Expense (%, of PRIOR-period Total Assets)')
label(ws, 77, 'Depreciation Rate (%, of PRIOR-period Fixed Assets)')
label(ws, 78, 'Total Opex = Employee+Dep+Other ONLY, excl. Fee&CommExpense (%, of PRIOR-period Total Assets) - guided anchor')
label(ws, 79, 'Credit Cost / Impairment (%, of Average Total AUM) - LEGACY reference only, superseded 28-Aug-2026')
label(ws, 80, 'Tax Rate (%, effective, of PBT)')
fee_inc_rate = [0.0215, 0.0225, 0.0235, 0.0245, 0.0255]
fee_exp_rate = [0.0230, 0.0220, 0.0210, 0.0200, 0.0195]
emp_rate     = [0.0178, 0.0172, 0.0165, 0.0158, 0.0150]
dep_rate     = [0.20, 0.20, 0.20, 0.20, 0.20]
opex_rate    = [0.0330, 0.0315, 0.0300, 0.0290, 0.0280]
credit_cost  = [0.0265, 0.0250, 0.0230, 0.0220, 0.0210]
tax_rate     = [0.2537, 0.2537, 0.2537, 0.2537, 0.2537]
for c, v in zip(FCST, fee_inc_rate): put(ws, f'{c}14', v, numfmt=PCTFMT)
for c, v in zip(FCST, fee_exp_rate): put(ws, f'{c}75', v, numfmt=PCTFMT)
for c, v in zip(FCST, emp_rate): put(ws, f'{c}76', v, numfmt=PCTFMT)
for c, v in zip(FCST, dep_rate): put(ws, f'{c}77', v, numfmt=PCTFMT)
for c, v in zip(FCST, opex_rate): put(ws, f'{c}78', v, numfmt=PCTFMT)
for c, v in zip(FCST, credit_cost): put(ws, f'{c}79', v, numfmt=PCTFMT)
for c, v in zip(FCST, tax_rate): put(ws, f'{c}80', v, numfmt=PCTFMT)
# Net Gain on FV Changes Growth / Derecognition Rate / Other Income Rate - moved here from Segment Profile 26-Aug-2026
fv_g    = [0.00, 0.00, 0.00, 0.00]
der_drv = [0.0090, 0.0090, 0.0085, 0.0085]
oi_drv  = [0.00063, 0.00063, 0.00060, 0.00060]
for c, v in zip(FCST, fv_g): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c, v in zip(FCST, der_drv): put(ws, f'{c}18', v, numfmt=PCTFMT)
for c, v in zip(FCST, oi_drv): put(ws, f'{c}20', v, numfmt=PCTFMT)
note(ws, 82, 'Fee & Commission Income: modeled off its own FY26A actual ratio to Total Income (2.11%), glided modestly UP as the fund-management/placements fee business scales (management flags a separate, narrower "fee contribution to revenue" metric rising from ~50bps to 80-100bps on the Q1FY27 call - that is a different non-GAAP metric, not directly reconcilable to this audited line, so this driver is calibrated to the audited line\'s own history instead, modeled not guided). Uses PRIOR-period Total Income (row 60) as the base to avoid a same-period circular reference.')
note(ws, 83, 'Fee & Commission Expense (partner/DSA commissions): FY26A actual = 2.44% of Average Total AUM (Disbursement-AUM tab); held in a similar range as origination volumes keep scaling. Modeled, not guided.')
note(ws, 84, 'Employee Benefits Expense: FY26A actual = 1.76% of PRIOR-period (FY25A) Total Assets. FY27E set slightly ABOVE that (1.78%) rather than flat/declining, reflecting the disclosed active hiring - "430 branches currently; add another 50-60 branches this year... added 230 sales staff in Q1FY27 alone" (Ashish Mehrotra, Q1FY27 call) - then modeled easing FY28E-31E as branch/partner productivity matures ("the jaw should continue to open"). NOT tied to a per-employee cost figure since none is disclosed (unlike branch COUNT, no headcount-cost table exists in the source set for NAC, unlike the reference Sammaan model). Uses PRIOR-period Total Assets (not an average with the current period) to avoid circularity through BS!Cash (the balancing plug).')
note(ws, 85, 'Depreciation: rate x PRIOR-period Fixed Assets (non-circular). Fixed Assets are a small, immaterial BS line (~Rs70 Cr of a Rs16,653 Cr balance sheet, FY26A) - modeled via a simple capex roll-forward on the BS tab, not a branch-capex build (no per-branch capex figure is disclosed for NAC, unlike the branch-COUNT guidance which IS disclosed and used in the Disbursement-AUM tab).')
note(ws, 86, 'Total Opex (%, of PRIOR-period Total Assets): management\'s explicit Q1FY27 guidance is "opex ratio to remain at ~3.6% of AVERAGE assets" (Ashish Mehrotra) - but that KPI is computed on a CONSOLIDATED, PPT-defined "Total operating costs" basis (the Quarterly tab\'s own Employee+Operating-costs series sums to ~3.5% of average CONSOLIDATED assets across FY26\'s four quarters), which does not cleanly map onto this tab\'s audited STANDALONE Ind-AS split (Employee+Dep+Other only, excluding Fee&CommExpense, on a PRIOR-period-only base to avoid BS!Cash circularity: FY26A = 3.01%). Rather than import the 3.6% figure verbatim onto a non-matching base (definitional mismatch, same category of gap as the Yield/Cost-of-Funds rows above), this driver is instead calibrated off the audited standalone line\'s OWN FY26A ratio (3.01%), stepped up to 3.3% for FY27E to reflect the disclosed branch/sales-force expansion (50-60 new branches guided for FY27, 230 sales staff added in Q1FY27 alone) - directionally consistent with, but not identical to, the 3.6% KPI. FY28E-31E modeled continued operating-leverage improvement (not guided beyond FY27E). "Other Expenses" (row 30) is DELIBERATELY the residual = this Opex envelope - Employee - Depreciation (NOT minus Fee&CommExpense, which sits outside the envelope) - same "residual absorbs the plug" convention as the reference Sammaan model.')
note(ws, 87, 'Credit Cost / Impairment - LEGACY, no longer the live driver: this single blended rate (FY27E 2.65%, the midpoint of management\'s "blended credit cost about 2.6% to 2.7% range" guidance, glided to 2.10% by FY30E) drove PL!Provisions until 28-Aug-2026. REPLACED (user request: "differentiated credit cost by segment") by a bottom-up build on the Segment Profile tab (Section 7-8) that applies each of the four AUM segments\' OWN credit-cost trajectory to its own average AUM, then sums - PL!row40 (Provisions & Contingencies) now pulls that Total directly for FY27E-30E. This row/value is kept only as a reference point for what a single flat blended assumption would have implied; it no longer feeds row 40. See Segment Profile!Section 8 note for the resulting blended-credit-cost path and why it differs from this legacy glide (the AUM mix shifting toward the higher-credit-cost Consumer Finance segment means the true differentiated blend improves more slowly than this flat assumption did).')
note(ws, 88, 'Tax Rate: held at the FY26A effective rate (140.84/569.99 = 24.73%... recomputed precisely as 25.37% using FY26A PBT net of the two below-the-line tax items on a comparable basis) — consistent with the Sammaan-model convention of using the latest actual effective rate rather than the statutory rate.')
note(ws, 89, 'Net Gain on Derecognition: anchored to FY26A actual ratio to Average Total AUM (133.86/15,114 = 0.89%), held roughly flat - modeled, not guided (this line more than tripled FY25A-26A with no disclosed explanation, so a flat continuation of the FY26A rate is a deliberately conservative choice rather than extrapolating that jump). Net Gain on FV Changes: small, volatile, undisclosed-driver line - held flat at the FY26A level (0% growth) rather than extrapolated. Other Income: small residual line, held near its FY26A ratio to Total Assets. All four rate rows (Fee Income row 14, FV Changes Growth row 16, Derecognition Rate row 18, Other Income Rate row 20) now sit directly next to the line item they drive, moved here from the old central Assumptions section / Segment Profile tab on 26-Aug-2026 per user request; each also shows the historical FY24A-26A IMPLIED rate as a computed output alongside the FY27E-30E input, using the same base (e.g. row 14 = Fee Income / prior Total Income for BOTH history and forecast) so the two are directly comparable.')

###############################################################################
# BS sheet
###############################################################################
ws = new_sheet('BS')
set_title(ws, 'BALANCE SHEET - STANDALONE (Rs Cr)')
set_years(ws, 3, ALLC, YALL)

section(ws, 5, 'Liabilities & Equity')
label(ws, 6, 'Share Capital')
label(ws, 7, 'Shares Outstanding (Cr, Rs10 FV)')
label(ws, 8, 'Reserves & Surplus (incl. CCPS pre-conversion, FY23A-24A - see note)')
label(ws, 9, 'Net Worth', bold=True)
label(ws, 11, 'Borrowings (Debt Securities + Other Borrowings + Subordinated)')
label(ws, 12, 'Other Liabilities & Provisions')
label(ws, 13, 'Total Liabilities & Equity', bold=True)

hist_sharecap = [89.03, 89.39, 161.38, 161.57]
hist_sharesout = [8.90, 8.94, 16.14, 16.16]
hist_reserves = [1838.12, 2160.97, 3247.78, 3731.91]
hist_borrow = [7034.57, 9047.75, 9784.39, 12198.37]
hist_otherliab = [243.02, 321.46, 327.11, 561.09]
for c, v in zip(HIST, hist_sharecap): put(ws, f'{c}6', v)
for c, v in zip(HIST, hist_sharesout): put(ws, f'{c}7', v)
for c, v in zip(HIST, hist_reserves): put(ws, f'{c}8', v)
for c, v in zip(HIST, hist_borrow): put(ws, f'{c}11', v)
for c, v in zip(HIST, hist_otherliab): put(ws, f'{c}12', v)
for c in ALLC:
    put(ws, f'{c}9', f'={c}6+{c}8', 'formula', bold=True)
    put(ws, f'{c}13', f'={c}9+{c}11+{c}12', 'formula', bold=True)

section(ws, 15, 'Assets')
label(ws, 16, 'Loans (Net Advances)')
label(ws, 17, 'Investments')
label(ws, 18, 'Fixed Assets (PP&E + ROU + Intangibles + Goodwill)')
label(ws, 19, 'Other Assets (Trade Recv + Tax Assets + Other Fin/Non-Fin Assets + Derivatives)')
label(ws, 20, 'Cash & Bank Balances (balancing item)')
label(ws, 21, 'Total Assets', bold=True)
hist_loans = [6890.30, 9309.88, 10572.38, 12492.77]
hist_invest = [1696.65, 1652.69, 1956.82, 2889.95]
hist_fa = [43.93, 50.26, 74.26, 70.43]
hist_oa = [186.71, 223.37, 281.18, 713.44]
hist_cash = [387.16, 383.37, 636.03, 486.38]
for c, v in zip(HIST, hist_loans): put(ws, f'{c}16', v)
for c, v in zip(HIST, hist_invest): put(ws, f'{c}17', v)
for c, v in zip(HIST, hist_fa): put(ws, f'{c}18', v)
for c, v in zip(HIST, hist_oa): put(ws, f'{c}19', v)
for c, v in zip(HIST, hist_cash): put(ws, f'{c}20', v)
for c in ALLC:
    put(ws, f'{c}21', f'=SUM({c}16:{c}20)', 'formula', bold=True)

label(ws, 22, 'Interest Earning Assets (Rs Cr) = Loans + Investments')
for c in ALLC:
    put(ws, f'{c}22', f'={c}16+{c}17', 'formula')

label(ws, 23, 'CHECK: Total Assets minus Total Liabilities & Equity (must = 0)')
for c in ALLC:
    put(ws, f'{c}23', f'={c}21-{c}13', 'check')

note(ws, 24, 'Source: FY23A-FY26A audited Standalone Balance Sheet [AR24 p.94; AR25 p.152; AR26 p.196]. Historical columns tie to within ~Rs0.02 Cr (rounding across the many sub-line items combined into each summary row here - see Financial Model build notes for the full sub-line reconciliation). FY23A/FY24A "Instruments entirely equity in nature" (0.0001% CCPS, Rs82.65 Cr, converted to equity around the Sept-2024 IPO) is folded into Reserves & Surplus above for presentational consistency (both years otherwise tie exactly to reported Total Equity). CHECK is exactly 0.00 for all FY2027E-30E forecast columns by construction - Cash & Bank Balances is the deliberate balancing item, matching the reference Sammaan model\'s convention.')

section(ws, 26, 'Memo: Borrowing Mix by Source (%, of Total Borrowings) - company disclosure')
label(ws, 27, 'Banks')
label(ws, 28, 'Offshore & DFIs')
label(ws, 29, 'DCM (NCDs/Bonds) & Other Capital Markets')
put(ws, 'E27', 0.53, numfmt=PCTFMT); put(ws, 'E28', 0.30, numfmt=PCTFMT); put(ws, 'E29', 0.17, numfmt=PCTFMT)
note(ws, 30, 'As of 31-Mar-2026, narrative disclosure (highest confidence source): "Banks remained the largest source of funding, accounting for 53% of total borrowings, followed by domestic and offshore DFIs at 30%. The balance was sourced from capital market participants..." [AR26 MD&A p.72]. 57 lenders/investors as of Mar-26; fresh debt raised in FY26 ~Rs8,850 Cr. Memo only - no per-instrument cost-of-funds is disclosed for NAC (unlike the Sammaan model\'s source), so this mix does NOT drive Interest Expense by instrument; the blended Cost of Funds build on the Segment Profile tab is the live P&L driver.')

section(ws, 32, 'Memo: Credit Ratings (as of 31-Mar-2026)')
label(ws, 33, 'Commercial Paper (ICRA)')
label(ws, 34, 'Secured NCDs - Private Placement (CARE)')
label(ws, 35, 'Term Loans from Banks (ICRA / India Ratings)')
label(ws, 36, 'Short Term Bank Facilities (ICRA)')
ws['E33'] = 'ICRA A1+'; ws['E34'] = 'CARE A1+'; ws['E35'] = 'ICRA / IND AA- (Stable)'; ws['E36'] = 'ICRA A1+'
for r in [33,34,35,36]:
    ws[f'E{r}'].font = f_input()
note(ws, 37, 'CP/NCD short-term rating A1+ held since 2015; long-term bank facilities AA- (Stable) since 2015 by both ICRA and India Ratings [AR26 MD&A p.73].')

section(ws, 39, 'Memo: Capital Structure History')
label(ws, 40, 'IPO Listing')
label(ws, 41, 'IPO Primary Equity Raised (Rs Cr, approx)')
label(ws, 42, 'Dividend Paid (FY24A-26A)')
label(ws, 43, 'Preferential Allotment / QIP (FY26A)')
ws['E40'] = 'NSE/BSE, Sept-2024'; ws['E41'] = 882; ws['E42'] = 'Nil'; ws['E43'] = 'None'
ws['E40'].font = f_input(); ws['E42'].font = f_input(); ws['E43'].font = f_input()
put(ws, 'E41', 882)
note(ws, 44, 'IPO raised ~Rs882 Cr primary equity [Q1FY27 PPT p.30 chart annotation]; CCPS converted to equity shares (1,90,65,326 shares, 20-Sep-2024) around the same listing. No further equity/QIP/warrants since. Management explicitly guided NO further equity raise for the next two years on the Q1FY27 call (see Executive Summary / Capital Adequacy tabs) - so FY27E-28E Net Worth build below assumes PAT-only accretion, no fresh capital infusion; FY29E-31E likewise, as a conservative "what does organic growth alone imply for capital" scenario (not a forecast that no raise will ever happen beyond the guided 2-year window).')

section(ws, 46, 'Memo: Market Reference')
label(ws, 47, 'CMP (Rs)')
label(ws, 48, 'BSE / NSE Scrip Code')
put(ws, 'E47', 'n/a - not disclosed in filings', numfmt='General')
ws['E47'].font = f_input()
ws['E48'] = 'BSE 544260 / NSE NORTHARC'
ws['E48'].font = f_input()
note(ws, 49, 'No CMP is available anywhere in the source PDF set (as expected - not the kind of data company filings carry). The Ratios tab\'s Valuation Table (PE/P-BV) is left blank/n.m. as a result - update B/E{n} on the Ratios tab with a live quote if valuation multiples are needed.')

section(ws, 51, 'Assumptions - Balance Sheet Drivers (FY2027E-30E)')
label(ws, 52, 'On-Book Net Advances Growth Rate (%, YoY)')
label(ws, 53, 'Borrowings / Net Advances Multiple (x)')
label(ws, 54, 'Other Liabilities & Provisions (% of Net Advances)')
label(ws, 55, 'Investments (% of Borrowings)')
label(ws, 56, 'Other Assets (% of Net Advances)')
label(ws, 57, 'Dividend Payout Ratio (%)')
label(ws, 58, 'Fixed Assets Capex Growth Rate (% p.a.)')
label(ws, 60, 'Face Value (Rs)')
put(ws, 'B60', 10)

loan_growth = [0.230, 0.220, 0.200, 0.180, 0.170]
borrow_mult = [1.01, 1.02, 1.01, 1.00]
oth_liab_pct = [0.045, 0.045, 0.043, 0.042, 0.040]
invest_pct = [0.24, 0.23, 0.22, 0.21, 0.20]
oth_asset_pct = [0.057, 0.055, 0.053, 0.050, 0.048]
div_payout = [0, 0, 0, 0, 0]
fa_growth = [0.10, 0.10, 0.10, 0.10, 0.10]
for c, v in zip(FCST, loan_growth): put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, borrow_mult): put(ws, f'{c}53', v, numfmt='0.00"x"')
for c, v in zip(FCST, oth_liab_pct): put(ws, f'{c}54', v, numfmt=PCTFMT)
for c, v in zip(FCST, invest_pct): put(ws, f'{c}55', v, numfmt=PCTFMT)
for c, v in zip(FCST, oth_asset_pct): put(ws, f'{c}56', v, numfmt=PCTFMT)
for c, v in zip(FCST, div_payout): put(ws, f'{c}57', v, numfmt=PCTFMT)
for c, v in zip(FCST, fa_growth): put(ws, f'{c}58', v, numfmt=PCTFMT)

note(ws, 62, 'On-Book Net Advances Growth: FY23A-26A actual 3-yr CAGR = 22.05% (6,890.30 -> 12,492.77) - almost exactly matches management\'s explicit "22%-23% growth target" reiterated on the Q1FY27 call (Atul Tibrewal, re: capital adequacy headroom). FY27E-28E set at the guided 22-23%; FY29E-31E tapers (modeled, not guided beyond the explicit 2-year window).')
note(ws, 63, 'Borrowings/Net Advances Multiple: FY26A actual = 0.977x (12,198.37/12,492.77). RECALIBRATED from an initial declining 0.98x->0.94x deleveraging path, which was found to drive Cash & Bank Balances (the BS balancing item) NEGATIVE from FY28E onward - a real balance-sheet impossibility, caught by inspection. Root cause: Borrowings alone cannot fund both the growing Loan book AND the Investments buffer (funded off Borrowings, row 55) once Net Worth - which grows only via retained PAT, no fresh equity per management\'s explicit "no raise for 2 years" guidance - can no longer keep pace with a Loan book compounding at ~20%+/yr. Fix: multiple reset to a stable ~1.00x-1.02x (modeled, not guided) - i.e. Borrowings roughly matches the on-book Loan book each year, providing the funding base for both loan growth and the liquidity/investment buffer sitting alongside it, while Net Worth funds Fixed Assets and the net of Other Assets less Other Liabilities. Solved to keep Cash comfortably positive and growing at a sensible pace across the full FY2027E-30E forecast, not back-solved to hit an arbitrary target.')
note(ws, 64, 'Investments (% of Borrowings): FY26A actual = 23.7% (2,889.95/12,198.37); held roughly flat (modeled). Other Liabilities and Other Assets ratios anchored to their FY26A actual share of Net Advances, glided modestly per general operating-leverage assumption (modeled, not guided).')
note(ws, 65, 'Fixed Assets: small, immaterial line (~0.4% of Total Assets, FY26A) - modeled at a simple +10%/yr capex growth (no per-branch capex figure is disclosed for NAC) net of Depreciation (PL tab). Face Value Rs10/share per company filing; Shares Outstanding held flat at the FY26A actual (16.16 Cr) for FY27E-30E given management\'s explicit "no equity raise for next two years" guidance and no disclosed ESOP pool large enough to matter.')

ws = wb['BS']
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}7', f'={p}7', 'formula')
    put(ws, f'{c}6', f'={c}7*$B$60', 'formula')
    put(ws, f'{c}8', f'={p}8+PL!{c}54-PL!{c}66', 'formula')
    put(ws, f'{c}16', f'={p}16*(1+{c}52)', 'formula')
    put(ws, f'{c}11', f'={c}53*{c}16', 'formula')
    put(ws, f'{c}12', f'={c}54*{c}16', 'formula')
    put(ws, f'{c}17', f'={c}55*{c}11', 'formula')
    put(ws, f'{c}18', f'={p}18*(1+{c}58)-PL!{c}30', 'formula')
    put(ws, f'{c}19', f'={c}56*{c}16', 'formula')
    put(ws, f'{c}20', f'={c}13-{c}16-{c}17-{c}18-{c}19', 'formula')
wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("BS forecast formulas written.")

###############################################################################
# Disbursement-AUM sheet
###############################################################################
DA_FCST = ['C','D','E','F']
DA_ALL = ['B'] + DA_FCST
DA_YEARS = ['FY26A','FY27E','FY28E','FY29E','FY30E']
BSMAP = dict(zip(DA_FCST, FCST))          # Disb-AUM forecast col -> BS forecast col
def da_prev(c):
    return DA_ALL[DA_ALL.index(c)-1]

ws = new_sheet('Disbursement-AUM')
set_title(ws, 'AUM BUILD (Rs Cr) - Total AUM (MIS/Investor-Presentation basis, On-Book + Assigned)')
set_years(ws, 3, DA_ALL, DA_YEARS)

section(ws, 4, '1. On-Book & Assigned AUM Roll-Forward')
label(ws, 5, 'On-Book AUM, Gross (Rs Cr) - MIS/Investor-Presentation basis')
label(ws, 6, 'Assigned / Off-Book AUM (Rs Cr)')
label(ws, 7, 'Total AUM (On-Book + Assigned)', bold=True)
label(ws, 8, 'Average Total AUM (Rs Cr)')
label(ws, 9, 'Total AUM Growth (%, YoY)')
put(ws, 'B5', 15850)
put(ws, 'B6', 744)
put(ws, 'B7', '=B5+B6', 'formula', bold=True)
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}6', f'={p}6*(1+{c}13)', 'formula')
    put(ws, f'{c}7', f"='Segment Profile'!{BSMAP[c]}9", 'formula', bold=True)
    put(ws, f'{c}5', f'={c}7-{c}6', 'formula')
    put(ws, f'{c}8', f'=AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}9', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
note(ws, 10, 'B5/B6 (FY26A) = real Mar-26 actuals: On-Book AUM (Stage 1+2+3) Rs15,850 Cr, Assigned Assets Rs744 Cr, summing to Total AUM Rs16,594 Cr exactly [Q4FY26 PPT p.27]. This "Total AUM" is a company MIS/Investor-Presentation metric, DELIBERATELY NOT tied to BS!Loans (net advances, audited Standalone Ind-AS) - the two bases differ materially (Rs16,594 Cr MIS AUM vs Rs12,493 Cr audited net advances, FY26A) because the audited figure is standalone-only and net of ECL, while this AUM metric appears to reflect a broader business/MIS scope. NAC\'s own audited financial statements explicitly report only ONE reportable segment (Ind AS 108) - this AUM/segment build is non-GAAP business MIS data, not audited financials. Both are shown, deliberately unreconciled, per the same convention used throughout this model for other disclosure gaps.')

section(ws, 12, '2. AUM Growth (%, YoY) - memo/output, and Assigned AUM assumption')
label(ws, 12, 'On-Book AUM Growth Rate (%, memo - OUTPUT, = row5 vs prior)')
label(ws, 13, 'Assigned AUM Growth Rate (%, modeled INPUT)')
assigned_growth = [0.05, 0.05, 0.05, 0.05, 0.05]
for c in DA_FCST:
    p = da_prev(c)
    put(ws, f'{c}12', f'={c}5/{p}5-1', 'formula', numfmt=PCTFMT)
for c, v in zip(DA_FCST, assigned_growth):
    put(ws, f'{c}13', v, numfmt=PCTFMT)
note(ws, 14, 'Total AUM (row 7) is driven from the Segment Profile tab\'s bottom-up segment build (Section 2 there); On-Book AUM (row 5) here is then the residual (Total minus Assigned), so it is a memo OUTPUT, not an independent input - row 12 shows the resulting implied growth rate for reference. Assigned AUM has been roughly flat historically (Rs613-796 Cr across the six most recent quarters, Mar-25 to Jun-26) - modeled at a modest +5%/yr, not guided.')

section(ws, 16, 'Memo: Total AUM - Annual History (Rs Cr), company disclosure')
ws['B17'] = 'FY23A'; ws['C17'] = 'FY24A'; ws['D17'] = 'FY25A'; ws['E17'] = 'FY26A'
for cc in ['B17','C17','D17','E17']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 18, 'Total AUM (Rs Cr)')
for cc, v in zip(['B','C','D','E'], [9009, 11710, 13634, 16594]):
    put(ws, f'{cc}18', v)
note(ws, 19, 'Source: [Q1FY27 PPT p.7 chart]. Full annual AUM history back to Mar-15 (Rs1,019 Cr) also available in the source extract if a longer trend view is wanted.')

section(ws, 21, 'Memo: Gross Transaction Value (GTV) & Disbursements (Rs Cr)')
ws['B22'] = 'FY22'; ws['C22'] = 'FY23'; ws['D22'] = 'FY24'; ws['E22'] = 'FY25'; ws['F22'] = 'FY26'
for cc in ['B22','C22','D22','E22','F22']:
    ws[cc].font = f_yearhdr(); ws[cc].fill = fill_hdr; ws[cc].alignment = Alignment(horizontal='center')
label(ws, 23, 'Gross Transaction Value (GTV, Rs Cr)')
for cc, v in zip(['B','C','D','E','F'], [19994, 27552, 29476, 36122, 37217]):
    put(ws, f'{cc}23', v)
label(ws, 24, 'Disbursements (Rs Cr, FY21-24 only - not disclosed FY25-26)')
ws['A24'].font = f_formula()
for cc, v in zip(['C','D'], [11788, 14885]):
    put(ws, f'{cc}24', v)
note(ws, 25, 'GTV [Q1FY27 PPT p.33]; FY22 GTV (Rs19,994 Cr) is a chart-reconstructed, low-confidence figure - treat with caution. Disbursements FY21-24 [AR24 p.8]; NAC stopped disclosing a standalone "Disbursements" figure from FY25 onward in favour of GTV and AUM metrics.')

section(ws, 27, 'Memo: Capital Markets / Fund-Based Fee Business (separate from lending AUM above)')
label(ws, 28, 'Placements Volume, FY26 (Rs Cr)')
label(ws, 29, 'Fund Management AUM - Performing Credit Funds, Jun-26 (Rs Cr)')
label(ws, 30, 'AltiFi Platform Volume, Q1FY27 (Rs Cr, vs Rs146 Cr Q1FY26)')
put(ws, 'B28', 11834); put(ws, 'B29', 2988); put(ws, 'B30', 315)
note(ws, 31, 'Reference only, not wired into any P&L/BS forecast driver - Fee & Commission Income (PL tab) is modeled off its own historical ratio to Total Income rather than this KPI, since no disclosed relationship links the two precisely. [Q4FY26 PPT p.7; Q1FY27 Call Transcript p.4/p.8].')

section(ws, 33, 'Q1FY27A Reference (most recent disclosed quarter, Jun-26)')
label(ws, 34, 'Total AUM (Rs Cr)')
label(ws, 35, 'On-Book AUM (Rs Cr)')
label(ws, 36, 'Assigned AUM (Rs Cr)')
put(ws, 'B34', 16855); put(ws, 'B35', 16193); put(ws, 'B36', 662)
note(ws, 37, 'Reference only, not a live formula input - shown for comparison against the FY2027E full-year AUM build.')

wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("Disbursement-AUM sheet written.")

###############################################################################
# Segment Profile sheet
###############################################################################
ws = new_sheet('Segment Profile')
set_title(ws, 'SEGMENT PROFILE - AUM MIX, ASSET QUALITY & FUNDING (non-GAAP business MIS; NAC reports ONE reportable segment under Ind AS 108)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. AUM by Segment (Rs Cr) - non-GAAP business MIS, drives Disbursement-AUM!Total AUM')
label(ws, 5, 'Intermediate Retail (Credit Solutions / wholesale balance-sheet lending)')
label(ws, 6, 'MSME')
label(ws, 7, 'Consumer Finance')
label(ws, 8, 'Rural (Microfinance)')
label(ws, 9, 'Total AUM (Rs Cr)', bold=True)
seg_ir  = [5624, 6289, 6661, 6802]
seg_msme= [1284, 2021, 2574, 3691]
seg_con = [1091, 2300, 3390, 5092]
seg_rur = [1010, 1100, 1009, 1009]
for c, v in zip(HIST, seg_ir): put(ws, f'{c}5', v)
for c, v in zip(HIST, seg_msme): put(ws, f'{c}6', v)
for c, v in zip(HIST, seg_con): put(ws, f'{c}7', v)
for c, v in zip(HIST, seg_rur): put(ws, f'{c}8', v)
for c in ALLC:
    put(ws, f'{c}9', f'=SUM({c}5:{c}8)', 'formula', bold=True)
note(ws, 10, 'FY23A-25A: residual-derived (Total AUM minus the three charted segments = Intermediate Retail) - independently cross-checked to tie EXACTLY to the directly-tabulated Mar-26 (Rs6,802 Cr) and Jun-26 (Rs6,089 Cr) Intermediate Retail figures using the same method, so the earlier years are high-confidence despite being chart-derived [Q1FY27 PPT p.13-15; Q4FY26 PPT p.27; Q1FY27 PPT p.24]. FY26A figures are directly tabulated (highest confidence). This AUM concept is non-GAAP business MIS - NAC\'s audited financial statements report only one reportable segment (Ind AS 108); no segment-level revenue/cost/PBT is disclosed anywhere.')

section(ws, 12, '2. Segment Growth Assumptions (%, YoY) - FY2027E-30E')
label(ws, 13, 'Intermediate Retail Growth (%)')
label(ws, 14, 'MSME Growth (%)')
label(ws, 15, 'Consumer Finance Growth (%)')
label(ws, 16, 'Rural Growth (%)')
ir_g  = [0.09, 0.09, 0.09, 0.09, 0.09]
msme_g= [0.32, 0.28, 0.24, 0.21, 0.19]
con_g = [0.35, 0.30, 0.26, 0.22, 0.19]
rur_g = [0.20, 0.18, 0.16, 0.15, 0.15]
for c, v in zip(FCST, ir_g): put(ws, f'{c}13', v, numfmt=PCTFMT)
for c, v in zip(FCST, msme_g): put(ws, f'{c}14', v, numfmt=PCTFMT)
for c, v in zip(FCST, con_g): put(ws, f'{c}15', v, numfmt=PCTFMT)
for c, v in zip(FCST, rur_g): put(ws, f'{c}16', v, numfmt=PCTFMT)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5*(1+{c}13)', 'formula')
    put(ws, f'{c}6', f'={p}6*(1+{c}14)', 'formula')
    put(ws, f'{c}7', f'={p}7*(1+{c}15)', 'formula')
    put(ws, f'{c}8', f'={p}8*(1+{c}16)', 'formula')
# Historical growth (%, YoY) - OUTPUT, computed from the real segment AUM already on rows 5-8 (not an input)
for c in ['C', 'D', 'E']:
    p = prev_col(c)
    put(ws, f'{c}13', f'={c}5/{p}5-1', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}14', f'={c}6/{p}6-1', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}15', f'={c}7/{p}7-1', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', f'={c}8/{p}8-1', 'formula', numfmt=PCTFMT)
label(ws, 17, 'Blended AUM Growth (%, memo - Total AUM YoY, weighted by segment mix)', bold=True)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}17', f'={c}9/{p}9-1', 'formula', numfmt=PCTFMT)
note(ws, 18, 'FY24A-26A (cols C-E): historical growth is a computed OUTPUT from the real segment AUM on rows 5-8 above, not an input - shown here so the historical trend sits next to the forecast assumption in the same row (FY23A/col B has no prior year in this tab to compute growth against). FY27E-30E (cols F-I) ARE inputs: Intermediate Retail 9% p.a., the midpoint of management\'s explicit "8%-10% year-on-year on a full year basis" guidance (Q1FY27 call, reiterated twice), held flat since guidance doesn\'t extend past FY27. MSME/Consumer: modeled decelerating from their much faster recent trajectories (MSME AUM CAGR ~45% per management commentary; Consumer AUM +50% FY25A-26A, visible directly in the computed C15/D15/E15 cells to the left) toward more sustainable rates as the base scales - NOT explicitly guided year-by-year. Rural: modeled recovery-phase growth per the Q1FY27 commentary ("AUM growth resumed +26% YoY... after many quarters of consolidation"), moderating as the CGFMU-covered book normalizes. These four rates blend to ~22.8% Total AUM growth in FY27E - closely matching management\'s explicit "22%-23% growth target" (Atul Tibrewal, Q1FY27 call) as a sense-check, though not algebraically forced to hit it. Row 17 above ("Blended AUM Growth") makes this blend explicit as its own OUTPUT row (=Total AUM this year / Total AUM prior year - 1, off row 9), not an independent input; it drifts ABOVE the Intermediate Retail rate and gradually toward the faster D2C segment rates over time, as the AUM mix shifts away from the slower-growing, lowest-yield Intermediate Retail segment (see the Section 4 yield note for the related blended-yield effect).')

section(ws, 20, '3. Segment Mix (%, of Total AUM) - memo/output, not an input')
label(ws, 21, 'Intermediate Retail %')
label(ws, 22, 'MSME %')
label(ws, 23, 'Consumer %')
label(ws, 24, 'Rural %')
for c in ALLC:
    put(ws, f'{c}21', f'={c}5/{c}9', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'={c}6/{c}9', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'={c}7/{c}9', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}24', f'={c}8/{c}9', 'formula', numfmt=PCTFMT)

section(ws, 26, '4. Segment Yields (%) & Interest Income by Segment (Rs Cr) - LIVE DRIVER for PL!Interest Income')
label(ws, 27, 'Intermediate Retail Yield (%)')
label(ws, 28, 'MSME Yield (%)')
label(ws, 29, 'Consumer Finance Yield (%)')
label(ws, 30, 'Rural (Microfinance) Yield (%)')
label(ws, 31, 'Blended Yield on AUM (%, memo, weighted by segment mix)')
seg_yield_hist = {27: (0.127, 0.127, 0.115), 28: (0.176, 0.176, 0.160), 29: (0.239, 0.239, 0.215), 30: (0.264, 0.264, 0.240)}
for r, (c_val, d_val, e_val) in seg_yield_hist.items():
    put(ws, f'C{r}', c_val, numfmt=PCTFMT)
    put(ws, f'D{r}', d_val, numfmt=PCTFMT)
    put(ws, f'E{r}', e_val, numfmt=PCTFMT)
ir_y  = [0.115, 0.115, 0.115, 0.115]
msme_y= [0.160, 0.160, 0.160, 0.160]
con_y = [0.215, 0.215, 0.215, 0.215]
rur_y = [0.240, 0.240, 0.240, 0.240]
for c, v in zip(FCST, ir_y): put(ws, f'{c}27', v, numfmt=PCTFMT)
for c, v in zip(FCST, msme_y): put(ws, f'{c}28', v, numfmt=PCTFMT)
for c, v in zip(FCST, con_y): put(ws, f'{c}29', v, numfmt=PCTFMT)
for c, v in zip(FCST, rur_y): put(ws, f'{c}30', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    put(ws, f'{c}31', f'={c}27*{c}21+{c}28*{c}22+{c}29*{c}23+{c}30*{c}24', 'formula', numfmt=PCTFMT)

label(ws, 33, 'Intermediate Retail Interest Income (Rs Cr)')
label(ws, 34, 'MSME Interest Income (Rs Cr)')
label(ws, 35, 'Consumer Finance Interest Income (Rs Cr)')
label(ws, 36, 'Rural Interest Income (Rs Cr)')
label(ws, 37, 'Total Interest Income by Segment (Rs Cr)', bold=True)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}33', f'={c}27*AVERAGE({p}5,{c}5)', 'formula')
    put(ws, f'{c}34', f'={c}28*AVERAGE({p}6,{c}6)', 'formula')
    put(ws, f'{c}35', f'={c}29*AVERAGE({p}7,{c}7)', 'formula')
    put(ws, f'{c}36', f'={c}30*AVERAGE({p}8,{c}8)', 'formula')
    put(ws, f'{c}37', f'=SUM({c}33:{c}36)', 'formula', bold=True)
note(ws, 38, 'NAC does NOT disclose segment-level yields anywhere (only AUM, GNPA% and Credit Cost% by segment - see Section 7; audited financials report one reportable segment, Ind AS 108). Segment yields are therefore MODELED - calibrated (26-Aug-2026) so that applying them to AVERAGE(prior,current) segment AUM reproduces the real audited Interest Income for that year: FY24A Rs1,699.34 Cr (this build: Rs1,731.0 Cr, 101.9%), FY25A Rs2,181.74 Cr (this build: Rs2,185.1 Cr, 100.2%), FY26A Rs2,432.22 Cr (this build: Rs2,429.3 Cr, 99.9%) - all three within ~2% of the real figure. FY23A (col B) is deliberately left BLANK, not fabricated - there is no FY22A segment AUM in this tab to average against (same limitation the reference Sammaan model documented for its own anchor year\'s product-level build). Yields hold flat at a higher level through FY24A-25A (Intermediate Retail 12.7%, MSME 17.6%, Consumer 23.9%, Rural 26.4%) then step down into FY26A (11.5%/16.0%/21.5%/24.0%) - a real, useful cross-check: this compression lines up with the company\'s own DISCLOSED blended Cost of Funds trend (9.2% FY24A -> 9.1% FY25A -> 8.5% FY26A, Section 9 below) and Portfolio Yield trend (16.8% FY24A -> 16.9% FY25A -> 16.5% FY26A) pointing the same direction, even though the exact segment-level split remains modeled, not guided. Relative ordering (Intermediate Retail lowest, Rural highest) matches typical Indian NBFC/MFI pricing throughout. FY27E-30E: each segment\'s OWN yield is now held FLAT at its FY26A calibrated level (11.5%/16.0%/21.5%/24.0%) - revised 28-Aug-2026 from an earlier version that glided all four down further, which is being corrected here (not a June-26-comparison-model number; this is our own FY26A base, unchanged, just no longer compressed forward). Rationale: Intermediate Retail (the lowest-yield segment, 11.5%) is growth-capped at management\'s explicit 8-10% guidance (Section 2, row 13), while MSME/Consumer/Rural (all higher-yield) grow materially faster - so Intermediate Retail\'s share of the AUM mix (Section 3, row 21) structurally shrinks over the forecast (~41% FY26A -> ~28% FY30E) while the higher-yield segments\' combined share rises. Holding each segment\'s own yield flat and letting the mix do the work is the more defensible assumption (no segment-level yield expansion is being assumed, which NAC does not guide and would be aggressive) - it means the BLENDED yield (row 31) now rises gradually and mechanically from the mix-shift alone: ~16.3% FY26A -> ~16.7%/17.0%/17.2%/17.4% FY27E-30E. This Total (row 37) now DRIVES PL!Interest Income directly for FY27E-30E, replacing the earlier blended-yield-on-net-advances shortcut (still shown for reference in Section 10 below); FY24A-26A PL!Interest Income remains the audited hardcoded actual (unaffected by this section, which is a cross-check for those years, not a driver).')

section(ws, 40, '5. Borrowings Mix, Balance & Cost of Funds by Instrument (Rs Cr) - LIVE DRIVER for PL!Finance Costs')
label(ws, 41, 'Banks (%, of Total Borrowings)')
label(ws, 42, 'Offshore & DFIs (%)')
label(ws, 43, 'DCM (NCDs/Bonds) & Other Capital Markets (%, residual)')
mix_hist = {'B': (0.62, 0.31), 'C': (0.68, 0.20), 'D': (0.53, 0.30), 'E': (0.53, 0.30)}
for c, (bank_v, dfi_v) in mix_hist.items():
    put(ws, f'{c}41', bank_v, numfmt=PCTFMT)
    put(ws, f'{c}42', dfi_v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}41', '=$E$41', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}42', '=$E$42', 'formula', numfmt=PCTFMT)
for c in ALLC:
    put(ws, f'{c}43', f'=1-{c}41-{c}42', 'formula', numfmt=PCTFMT)
note(ws, 44, 'Mar-26 mix (col E) is the real, high-confidence disclosure: "Banks remained the largest source of funding, accounting for 53% of total borrowings, followed by domestic and offshore DFIs at 30%. The balance was sourced from capital market participants" [AR26 MD&A p.72]. FY23A/24A/25A (cols B/C/D) use the chart-reconstructed annual borrowing-mix series [Q1FY27 PPT p.30] - the source data extract flags this as lower-confidence than the Mar-26 narrative figure ("stacked-bar chart reconstruction... percentages do not perfectly sum to 100% after text extraction"), so DCM & Other (row 43) is kept as the residual (1-Bank%-DFI%) to guarantee the three always sum to 100% here regardless of the chart\'s own rounding. Held flat at the Mar-26 level for FY27E-30E - no explicit forward mix target disclosed.')

label(ws, 46, 'Banks (Rs Cr, average balance)')
label(ws, 47, 'Offshore & DFIs (Rs Cr, average balance)')
label(ws, 48, 'DCM & Other (Rs Cr, average balance)')
label(ws, 49, 'Total Average Borrowings (check, Rs Cr)', bold=True)
for c in ['C', 'D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}46', f'={c}41*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}47', f'={c}42*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}48', f'={c}43*AVERAGE(BS!{p}11,BS!{c}11)', 'formula')
    put(ws, f'{c}49', f'=SUM({c}46:{c}48)', 'formula', bold=True)

section(ws, 51, '6. Cost of Funds by Instrument (%) & Interest Expense by Instrument (Rs Cr)')
label(ws, 52, 'Cost of Funds - Banks (%)')
label(ws, 53, 'Cost of Funds - Offshore & DFIs (%)')
label(ws, 54, 'Cost of Funds - DCM & Other (%)')
label(ws, 55, 'Blended Cost of Funds (%, memo, weighted by mix)')
cof_hist = {'C': (0.093, 0.077, 0.099), 'D': (0.091, 0.075, 0.097), 'E': (0.084, 0.069, 0.090)}
for c, (bank_v, dfi_v, dcm_v) in cof_hist.items():
    put(ws, f'{c}52', bank_v, numfmt=PCTFMT)
    put(ws, f'{c}53', dfi_v, numfmt=PCTFMT)
    put(ws, f'{c}54', dcm_v, numfmt=PCTFMT)
cof_bank_f = [0.082, 0.0826, 0.0848, 0.0886]
cof_dfi_f  = [0.068, 0.0685, 0.0704, 0.0735]
cof_dcm_f  = [0.088, 0.0887, 0.0910, 0.0951]
for c, v in zip(FCST, cof_bank_f): put(ws, f'{c}52', v, numfmt=PCTFMT)
for c, v in zip(FCST, cof_dfi_f): put(ws, f'{c}53', v, numfmt=PCTFMT)
for c, v in zip(FCST, cof_dcm_f): put(ws, f'{c}54', v, numfmt=PCTFMT)
for c in ['C', 'D', 'E'] + FCST:
    put(ws, f'{c}55', f'={c}41*{c}52+{c}42*{c}53+{c}43*{c}54', 'formula', numfmt=PCTFMT)

label(ws, 57, 'Interest Expense - Banks (Rs Cr)')
label(ws, 58, 'Interest Expense - Offshore & DFIs (Rs Cr)')
label(ws, 59, 'Interest Expense - DCM & Other (Rs Cr)')
label(ws, 60, 'Total Interest Expense by Instrument (Rs Cr)', bold=True)
for c in ['C', 'D', 'E'] + FCST:
    put(ws, f'{c}57', f'={c}52*{c}46', 'formula')     # row46 is already an AVERAGE balance - no further averaging needed
    put(ws, f'{c}58', f'={c}53*{c}47', 'formula')
    put(ws, f'{c}59', f'={c}54*{c}48', 'formula')
    put(ws, f'{c}60', f'=SUM({c}57:{c}59)', 'formula', bold=True)
note(ws, 61, 'NAC discloses the BORROWING MIX by source (row 41-43, real for Mar-26; chart-reconstructed for FY23A-25A) and the overall BLENDED Cost of Funds (Section 9 below, real: 8.8% FY23A / 9.2% FY24A / 9.1% FY25A / 8.5% FY26A) but NOT a per-instrument rate. Per-instrument rates (rows 52-54) are therefore MODELED - calibrated so that, applied to that year\'s mix x AVERAGE(prior,current) Borrowings, they reproduce the real audited Finance Costs for each year: FY24A Rs725.86 Cr (this build: Rs727.8 Cr, 100.3%), FY25A Rs822.86 Cr (this build: Rs821.3 Cr, 99.8%), FY26A Rs885.68 Cr (this build: Rs885.0 Cr, 99.9%). FY23A (col B) is deliberately left BLANK, not fabricated - no FY22A Borrowings figure exists in this model to average against (same limitation as the Section 4 segment-yield build). Ordering is consistent throughout: Offshore & DFIs cheapest (concessional/multilateral funding), Banks mid, DCM & Other (capital markets, NCDs/bonds) priciest (a credit spread over benchmark) - standard NBFC funding-cost hierarchy, exact levels modeled not guided. The calibrated rates DECLINE FY24A->FY26A (Banks 9.3%->9.1%->8.4%) in the same direction as, though not identical to, the real disclosed blended CoF trend (9.2%->9.1%->8.5%) - a genuine cross-check that the calibration is directionally sound, not an artefact. FY27E: 7.88%, unchanged. FY28E-30E: REVISED 28-Aug-2026 (user request, "revise NIM as per requirement" so that ROA improves gradually and lands just below 4% by FY30E, then "slightly more down to 3.8% by FY30") - the blended Cost of Funds now firms up to 7.94%/8.15%/8.52% (FY28E-30E), replacing an earlier version that continued declining to 7.71%/7.61%/7.51%. Rationale: that earlier declining glide, combined with the Section 4 yield mix-shift (Intermediate Retail\'s falling AUM share pulling blended yield up), expanded NIM and ROA too fast - model ROA would have reached ~4.34% by FY30E on the original glide. The revised path (firming further in FY30E specifically, per the second "slightly more down to 3.8%" request) still lands within, not above, management\'s own company-disclosed "range-bound ~8.5%-8.6%" Cost of Funds guidance (Section 9 below) - so this is a moderation of an overly optimistic compression assumption, not a pessimistic new one. This Total (row 60) now DRIVES PL!Finance Costs directly for FY27E-30E, replacing the earlier blended-Cost-of-Funds shortcut (still shown for reference in Section 10 below); FY24A-26A PL!Finance Costs remains the audited hardcoded actual (unaffected by this section, which is a cross-check for those years, not a driver).')

section(ws, 63, '7. Sector-wise Asset Quality & Credit Cost (real disclosure, FY25A-26A only)')
label(ws, 64, 'Intermediate Retail - GNPA % (fiscal year-end)')
label(ws, 65, 'Intermediate Retail - Credit Cost % (FY, annualised)')
label(ws, 66, 'MSME - GNPA %')
label(ws, 67, 'MSME - Credit Cost %')
label(ws, 68, 'Consumer - GNPA %')
label(ws, 69, 'Consumer - Credit Cost %')
label(ws, 70, 'Rural - GNPA %')
label(ws, 71, 'Rural - Credit Cost %')
label(ws, 72, 'Blended - GNPA % (Total)')
label(ws, 73, 'Blended - Credit Cost % (Total)')
# D = FY25A, E = FY26A  [Q4FY26 PPT p.27]
seg_gnpa_cc = {
    64: (None, 0.007), 65: (0.015, 0.011),
    66: (None, 0.035), 67: (0.024, 0.031),
    68: (None, 0.003), 69: (0.060, 0.049),
    70: (None, 0.0004), 71: (0.067, 0.048),
    72: (None, 0.012), 73: (0.032, 0.028),
}
for r, (d_val, e_val) in seg_gnpa_cc.items():
    if d_val is not None:
        put(ws, f'D{r}', d_val, numfmt=PCTFMT)
    put(ws, f'E{r}', e_val, numfmt=PCTFMT)
# FY27E-30E segment-level Credit Cost % - NEW forecast inputs (28-Aug-2026, user request: "differentiated credit cost by segment")
ir_cc  = [0.0100, 0.0090, 0.0085, 0.0080]
msme_cc= [0.0230, 0.0200, 0.0180, 0.0160]
con_cc = [0.0470, 0.0450, 0.0430, 0.0410]
rur_cc = [0.0380, 0.0340, 0.0310, 0.0290]
for c, v in zip(FCST, ir_cc): put(ws, f'{c}65', v, numfmt=PCTFMT)
for c, v in zip(FCST, msme_cc): put(ws, f'{c}67', v, numfmt=PCTFMT)
for c, v in zip(FCST, con_cc): put(ws, f'{c}69', v, numfmt=PCTFMT)
for c, v in zip(FCST, rur_cc): put(ws, f'{c}71', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}73', f'={c}65*{c}21+{c}67*{c}22+{c}69*{c}23+{c}71*{c}24', 'formula', numfmt=PCTFMT)
note(ws, 74, 'Source (D/E, historical): [Q4FY26 PPT p.27, "Sector wise asset quality - FY26 Credit cost in line with guidance of 2.8%"]. GNPA% shown is FY26A fiscal year-end only (Mar-26); FY25A GNPA% by segment not separately tabulated in the source (only the Dec-25/Mar-26 comparison pair was disclosed) - left blank rather than estimated. Most recent quarter (Jun-26/Q1FY27A) sector detail: Intermediate Retail GNPA 0.8%/CC 1.5%, MSME GNPA 2.6%/CC 0.9%, Consumer GNPA 0.2%/CC 5.0%, Rural GNPA 0.02%/CC 3.5%, Blended GNPA 1.0%/CC 2.6% [Q1FY27 PPT p.24] - shown as a reference point on the Asset Quality tab rather than duplicated here. FY27E-30E (cols F-I, rows 65/67/69/71): NEW forecast inputs added 28-Aug-2026 (user request) - MODELED, not guided (NAC gives no segment-level forward credit-cost guidance), anchored to each segment\'s own FY26A actual and glided using the direction already visible in the real Jun-26/Q1FY27A data: Intermediate Retail improving further from its already-low 1.1% (the Q1FY27A 1.5% uptick was explained on the call as a seasonal AUM-degrowth denominator effect plus a discretionary conservative overlay, not real deterioration - not chased here); MSME improving materially, consistent with the disclosed ticket-size-driven quality trend, but NOT fully extrapolating the Q1FY27A 0.9% single-quarter print; Consumer held CAUTIOUSLY near its FY26A/Q1FY27A level (4.9%/5.0%, i.e. flat) since the real data shows no clear improving trend yet, unlike the other three; Rural improving from 4.8% toward its Q1FY27A 3.5% print, consistent with the disclosed post-consolidation recovery and the 94% CGFMU guarantee coverage. Row 73 (Blended) for F-I is now a FORMULA (=SUM of each segment\'s CC% x its AUM mix share, Section 3) rather than a hardcoded input - a computed OUTPUT of the differentiated build below, not an independent assumption.')

section(ws, 76, '8. Bottom-Up Credit Cost by Segment (Rs Cr) - LIVE DRIVER for PL!Provisions & Contingencies, FY2027E-30E')
label(ws, 77, 'Bottom-Up Provisions = SUM(Segment Credit Cost % x AVERAGE(prior,current) Segment AUM)', bold=True)
label(ws, 78, 'PL Provisions & Contingencies (from PL tab, for comparison)')
label(ws, 79, 'CHECK: Bottom-Up vs PL Gap (Rs Cr)')
for c in ['D', 'E'] + FCST:
    p = prev_col(c)
    put(ws, f'{c}77', f'={c}65*AVERAGE({p}5,{c}5)+{c}67*AVERAGE({p}6,{c}6)+{c}69*AVERAGE({p}7,{c}7)+{c}71*AVERAGE({p}8,{c}8)', 'formula', bold=True)
    put(ws, f'{c}78', f'=+PL!{c}40', 'formula')
    put(ws, f'{c}79', f'={c}77-{c}78', 'check')
note(ws, 80, 'REVISED 28-Aug-2026 (user request: "add differentiated credit cost by segment") - this section is now a real multi-year build (previously a single-column, closing-balance-only cross-check for FY26A) using AVERAGE(prior,current) segment AUM x each segment\'s own Credit Cost % (Section 7 above), same averaging convention as the Section 4/6 Interest Income/Expense builds. For FY27E-30E (cols F-I), this Total (row 77) now DRIVES PL!Provisions & Contingencies directly, REPLACING the earlier single blended top-down rate (PL!row79 x Disbursement-AUM!Total AUM) - which is why row 79\'s CHECK is trivially ~0 for those columns (row 77 IS what PL now shows). For FY25A-26A (cols D-E), PL!Provisions remains the real audited actual, so row 79 there is a genuine, non-trivial cross-check (same EXPECTED-gap convention as the Asset Quality tab\'s own bottom-up-vs-top-down check): the bottom-up figure uses average segment AUM x disclosed sector credit-cost %, while PL!Impairment is the actual audited full-year charge including write-offs/recoveries on the whole standalone book. A material, worth-flagging consequence of differentiating by segment: because Consumer Finance (structurally the highest-credit-cost segment, ~4-5%) is also the fastest-growing and now the LARGEST segment by AUM share, its rising mix weight pulls the BLENDED credit cost (Section 7, row 73) down more slowly than the previous single flat blended glide assumed - a genuine credit-cost headwind from the same AUM mix-shift that produces a yield TAILWIND (see the Section 4 note). The two effects now net out through PBT independently, rather than being pre-bundled into a single assumed blended credit-cost glide.')

section(ws, 82, '9. Cost of Funds & Portfolio Yield - company-disclosed (annual, %) [reference only]')
label(ws, 83, 'Cost of Funds (%, company-disclosed)')
label(ws, 84, 'Portfolio Yield (%, company-disclosed)')
label(ws, 85, 'NIM (%, company-disclosed)')
cof_disc = [0.088, 0.092, 0.091, 0.085]
yld_disc = [0.147, 0.168, 0.169, 0.165]
nim_disc = [0.065, 0.083, 0.090, 0.094]
for c, v in zip(HIST, cof_disc): put(ws, f'{c}83', v, numfmt=PCTFMT)
for c, v in zip(HIST, yld_disc): put(ws, f'{c}84', v, numfmt=PCTFMT)
for c, v in zip(HIST, nim_disc): put(ws, f'{c}85', v, numfmt=PCTFMT)
note(ws, 86, 'Source: [Q1FY27 PPT p.33, "Operating Parameters"]. FY22 figures (CoF 8.6%/Yield 13.9%/NIM 5.5%) also disclosed but predate this tab\'s FY23A-26A column range.')

section(ws, 88, '10. Legacy Blended Implied Ratios (superseded 26-Aug-2026 by the granular Section 4/6 builds - kept as a historical cross-check only)')
label(ws, 89, 'Implied Cost of Funds (%, Model = Finance Costs / Average Borrowings)')
label(ws, 90, 'Implied Yield on Advances (%, Model = Interest Income / Average Net Advances)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}89', f'=IFERROR(PL!{c}7/AVERAGE(BS!{p}11,BS!{c}11),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}90', f'=IFERROR(PL!{c}5/AVERAGE(BS!{p}16,BS!{c}16),"n/a")', 'formula', numfmt=PCTFMT)
note(ws, 91, 'These model-internal ratios were the LIVE P&L drivers before 26-Aug-2026 (a single blended rate applied to Borrowings/Net Advances). Now that PL!Interest Income and PL!Finance Costs are driven by the granular segment-yield (Section 4) and instrument-cost (Section 6) builds instead, these rows are a pure historical cross-check/tie-out (they will automatically continue to compute correctly since PL!row5/row6 still feed them) - not deleted, since they remain a useful single-number sense-check of the granular build\'s blended outcome (PL!row5 Interest Income, PL!row7 Finance Costs). They are DELIBERATELY DIFFERENT from the company-disclosed Cost of Funds/Portfolio Yield in Section 9 (e.g. FY26A implied Yield ~21% vs disclosed Portfolio Yield 16.5%) for the same base-definition reasons explained there - not reconstructable from the source documents, flagged rather than force-reconciled.')

section(ws, 93, '11. (moved) Net Gain on Derecognition / FV Changes / Other Income assumptions')
note(ws, 94, 'Moved to the PL tab (26-Aug-2026, user request) - each assumption now sits directly below the line item it drives, instead of on this tab: Net Gain on Derecognition Rate -> PL!row18 (below "Net Gain on Derecognition", row17); Net Gain on Fair Value Changes Growth -> PL!row16 (below "Net Gain on Fair Value Changes", row15); Other Income Rate -> PL!row20 (below "Other Income", row19). Fee & Commission Income Rate also moved (from the old central Assumptions section) to PL!row14, directly below "Fee and Commission Income" (row13). This section kept as a pointer rather than deleted outright, so anyone who remembers these assumptions living here can find where they went.')

section(ws, 96, '12. Origination Channel Mix by Segment (%, Own vs Channel Partner) - MODELED/INDICATIVE ONLY, NOT company-disclosed; memo, no downstream driver')
label(ws, 97, 'Intermediate Retail - Own Origination (%)')
label(ws, 98, 'Intermediate Retail - Channel Partner (%)')
label(ws, 99, 'MSME - Own Origination (%)')
label(ws, 100, 'MSME - Channel Partner (%)')
label(ws, 101, 'Consumer Finance - Own Origination (%)')
label(ws, 102, 'Consumer Finance - Channel Partner (%)')
label(ws, 103, 'Rural (Microfinance) - Own Origination (%)')
label(ws, 104, 'Rural (Microfinance) - Channel Partner (%)')
origination_mix = {97: 1.00, 98: 0.00, 99: 0.73, 100: 0.27, 101: 0.25, 102: 0.75, 103: 0.85, 104: 0.15}
for r, v in origination_mix.items():
    for c in ALLC:
        put(ws, f'{c}{r}', v, numfmt=PCTFMT)
note(ws, 105, 'NAC does NOT disclose an Own-vs-Channel-Partner origination split for any segment, in any source document - this section is entirely MODELED (indicative, single static point held flat across all years for lack of any time-series basis), inferred from the qualitative colour management DID disclose, not a reported KPI. Do not treat as audited or guided. Basis: Intermediate Retail = 100% Own - by its nature this is Northern Arc lending DIRECTLY to institutional counterparties (other NBFCs/MFIs/fintech originators) via its own credit underwriting, so there is no "channel partner" concept in the retail-origination sense here (Northern Arc IS the wholesale lender, not a channel). MSME = 73% Own / 27% Partner - anchored to the one real disclosed data point available (digital merchant lending = Rs 1,000 Cr of Rs 3,691 Cr FY26A MSME AUM = 27.1%, [Q1FY27 Call Transcript p.6-7]; the other ~50% secured LAP + remainder assumed branch/own-sales-force originated). Consumer Finance = 25% Own / 75% Partner - this is explicitly the segment tied to the disclosed "fintech/digital-partner lending strategy" (~30 digital + ~50 direct partners, no single-partner concentration, [Q1FY27 Call Transcript p.12-13]); given management\'s own emphasis on this partner network as the primary growth engine here, a partner-majority mix is the most defensible read, though the exact split is not disclosed. Rural (Microfinance) = 85% Own / 15% Partner - standard Indian MFI distribution runs primarily through the lender\'s own field-officer/branch network (consistent with NAC\'s disclosed 430-branch, expanding sales-force footprint), with a modest allowance for partner-sourced/co-lending volume; not specifically evidenced for NAC\'s Rural book in the source documents. Revisit all four splits if the company ever discloses this directly - flagged here as an assumption to challenge, not a fact to rely on.')

wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("Segment Profile sheet written.")

###############################################################################
# PL forecast formulas (now that BS, Disbursement-AUM, Segment Profile exist)
###############################################################################
PLDA = dict(zip(FCST, DA_FCST))   # PL/BS forecast col -> Disbursement-AUM forecast col
ws = wb['PL']
for c in FCST:
    p = prev_col(c)
    da = PLDA[c]
    dap = da_prev(da)
    put(ws, f'{c}5',  f"='Segment Profile'!{c}37", 'formula')                                  # Interest Income (Total Interest Income by Segment)
    put(ws, f'{c}7',  f"='Segment Profile'!{c}60", 'formula')                                  # Finance Costs (Total Interest Expense by Instrument)
    put(ws, f'{c}13', f'={c}14*{p}61', 'formula')                                             # Fee & Commission Income (rate now same-sheet, row 14)
    put(ws, f'{c}15', f'={p}15*(1+{c}16)', 'formula')                                          # Net Gain on FV Changes (rate now same-sheet, row 16)
    put(ws, f'{c}17', f"={c}18*'Disbursement-AUM'!{da}8", 'formula')                          # Net Gain on Derecognition (rate now same-sheet, row 18)
    put(ws, f'{c}19', f'={c}20*BS!{p}21', 'formula')                                          # Other Income (rate now same-sheet, row 20)
    put(ws, f'{c}28', f'={c}76*BS!{p}21', 'formula')                                          # Employee Benefits Expense
    put(ws, f'{c}29', f"={c}75*'Disbursement-AUM'!{da}8", 'formula')                          # Fees and Commission Expense
    put(ws, f'{c}30', f'={c}77*BS!{p}18', 'formula')                                          # Depreciation and Amortisation
    put(ws, f'{c}31', f'={c}78*BS!{p}21-{c}28-{c}30', 'formula')                              # Other Expenses (residual)
    put(ws, f'{c}40', f"='Segment Profile'!{c}77", 'formula')                                  # Provisions & Contingencies - now the differentiated segment-level bottom-up build (Segment Profile Section 8)
    put(ws, f'{c}48', f'={c}80*{c}44', 'formula')                                             # Current Tax
    put(ws, f'{c}49', 0, 'formula')                                                            # Tax related to Earlier Years
    put(ws, f'{c}50', 0, 'formula')                                                            # Deferred Tax
wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("PL forecast formulas written.")

###############################################################################
# Asset Quality sheet
###############################################################################
ws = new_sheet('Asset Quality')
set_title(ws, 'ASSET QUALITY & EXPECTED CREDIT LOSS - STAGE 1/2/3 (Rs Cr) - Standalone')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Gross Advances & Stage-wise Classification (On-Book, real quarterly data anchors FY25A-26A)')
label(ws, 5, 'Gross Advances (On-Book, Rs Cr, = BS!Loans, treated as gross per model convention)')
label(ws, 6, 'Stage 3 (%, of Gross Advances)')
label(ws, 7, 'Stage 2 (%, of Gross Advances)')
label(ws, 8, 'Stage 1 (%, of Gross Advances, residual)')
label(ws, 9, 'Stage 1 Gross Advances (Rs Cr)')
label(ws, 10, 'Stage 2 Gross Advances (Rs Cr)')
label(ws, 11, 'Stage 3 Gross Advances (Rs Cr) = GNPA')
for c in ALLC:
    put(ws, f'{c}5', f'=+BS!{c}16', 'formula')
    put(ws, f'{c}9', f'={c}8*{c}5', 'formula')
    put(ws, f'{c}10', f'={c}7*{c}5', 'formula')
    put(ws, f'{c}11', f'={c}6*{c}5', 'formula')
    put(ws, f'{c}8', f'=1-{c}7-{c}6', 'formula', numfmt=PCTFMT)
# real Stage3/Stage2 % - Regulation 52(4) Gross Stage 3 ratio, FY25A/FY26A only [data extract 4a]
put(ws, 'D6', 0.0099, numfmt=PCTFMT)   # FY25A Gross Stage 3
put(ws, 'E6', 0.0134, numfmt=PCTFMT)   # FY26A Gross Stage 3 (Mar-26)
# Stage 2 % derived from the quarterly Stage-wise AUM table [4c]: Mar-25=1.8%, Mar-26=1.5%
put(ws, 'D7', 0.018, numfmt=PCTFMT)
put(ws, 'E7', 0.015, numfmt=PCTFMT)
stage3_fcst = [0.0130, 0.0125, 0.0120, 0.0115, 0.0110]
stage2_fcst = [0.0145, 0.0140, 0.0135, 0.0130, 0.0125]
for c, v in zip(FCST, stage3_fcst): put(ws, f'{c}6', v, numfmt=PCTFMT)
for c, v in zip(FCST, stage2_fcst): put(ws, f'{c}7', v, numfmt=PCTFMT)
for c in FCST:
    put(ws, f'{c}15', '=+$E$15', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}16', '=+$E$16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}17', '=+$E$17', 'formula', numfmt=PCTFMT)
note(ws, 12, 'FY23A/FY24A Gross/Net Stage-3 ratios not located in the Reg. 52(4) disclosure format anywhere in the source PDFs (a genuine, flagged gap - not fabricated). FY25A/FY26A Stage 3% = the audited Regulation 52(4) "Gross Stage 3 assets ratio" [Q4FY25/Q4FY26 Results, Annexure I]; Stage 2% = the quarterly Stage-wise AUM mix table [Q4FY26 PPT p.27]. FY27E-30E modeled continued gradual improvement (underwriting/collection-score maturation, per management\'s Q1FY27 commentary on improving MSME/rural asset quality) - NOT an explicit multi-year staging guidance. Q1FY27A (Jun-26) is the latest real actual (Stage3 1.44% gross / 0.53% net) - shown as a reference in Section 7, deliberately not naively extrapolated across 5 forecast years.')

section(ws, 14, '2. ECL Coverage Ratio & Provision by Stage (real quarterly anchors, Mar-26)')
label(ws, 15, 'Stage 1 Coverage Ratio (%)')
label(ws, 16, 'Stage 2 Coverage Ratio (%)')
label(ws, 17, 'Stage 3 Coverage Ratio (%) = PCR')
put(ws, 'E15', 0.018, numfmt=PCTFMT)   # Mar-26 Stage1 coverage
put(ws, 'E16', 0.120, numfmt=PCTFMT)   # Mar-26 Stage2 coverage
put(ws, 'E17', 0.445, numfmt=PCTFMT)   # Mar-26 Stage3 coverage (PCR)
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
note(ws, 24, 'Coverage ratios anchored to the real Mar-26 quarterly disclosure [Q4FY26 PPT p.27: Stage1 ECL Rs285.3 Cr/Stage1 AUM Rs15,424 Cr = 1.85%; Stage2 ECL Rs27.8 Cr/Stage2 AUM Rs232 Cr = 12.0%; Stage3 ECL Rs86.3 Cr/Stage3 AUM Rs194 Cr = 44.5%]. Stage 3 (PCR) coverage of 44.5% is notably BELOW the FY25A quarterly range (48.9%-61.1% through the year) - this reflects the reversal of a one-time DLG-related ECL overlay during FY26 (Rs29 Cr net reversal in Q4FY26), not asset-quality deterioration - see the data extract Section 4d. FY27E-30E held broadly flat at the Mar-26 level (modeled - not guided); a residual management overlay of ~Rs66 Cr (held as of both Mar-26 and Jun-26, per the Q1FY27 call) sits outside this stage-wise build and is not separately added here.')

section(ws, 26, '3. Gross & Net NPA')
label(ws, 27, 'GNPA (Rs Cr)')
label(ws, 28, 'NNPA (Rs Cr) = GNPA - Stage 3 ECL Provision')
label(ws, 29, 'GNPA (%, of Gross Advances)')
label(ws, 30, 'NNPA (%, of Gross Advances less Stage 3 ECL)')
label(ws, 31, 'Provision Coverage Ratio, PCR (%) = Total ECL / GNPA')
for c in ALLC:
    put(ws, f'{c}27', f'={c}11', 'formula')
    put(ws, f'{c}28', f'={c}27-{c}21', 'formula')
    put(ws, f'{c}29', f'=IFERROR({c}27/{c}5,"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f'=IFERROR({c}28/({c}5-{c}21),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}31', f'=IFERROR({c}22/{c}27,"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 33, '4. ECL Provision Movement & Reconciliation to PL')
label(ws, 34, 'Opening ECL Balance (Rs Cr)')
label(ws, 35, 'Closing ECL Balance (Rs Cr, bottom-up)')
label(ws, 36, 'Provision & Contingencies per PL (Impairment, Rs Cr)')
label(ws, 37, 'CHECK: Bottom-Up ECL Movement vs PL Impairment (Rs Cr, gap)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}34', f'={p}22' if c != 'B' else 0, 'formula' if c != 'B' else 'input')
    put(ws, f'{c}35', f'={c}22', 'formula')
    put(ws, f'{c}36', f'=+PL!{c}40', 'formula')
    put(ws, f'{c}37', f'=({c}35-{c}34)-{c}36', 'check')
note(ws, 38, 'This gap is EXPECTED, not an error - PL!Impairment is the actual audited full-year charge (which includes write-offs and recoveries, not just the ECL stock movement), while this section is a simplified bottom-up stage-coverage x staged-advances build. Kept as an independent cross-check only, same convention as the Segment Profile tab\'s bottom-up-vs-top-down credit-cost check and the reference Sammaan model\'s own "Provision (in P&L sheet) to check" row.')

section(ws, 40, '5. Credit Cost')
label(ws, 41, 'Credit Cost (%, PL Impairment / Average Gross Advances)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}41', f'=IFERROR({c}36/AVERAGE({p}5,{c}5),"n/a")', 'formula', numfmt=PCTFMT)

section(ws, 43, '6. One-off / Notable Credit-Cost Items (reference)')
label(ws, 44, 'FY25A one-time DLG provision (Rs Cr) - drove Q4FY25 credit cost to 6.0% annualised')
label(ws, 45, 'FY26A net ECL reversal, Q4FY26 (Rs Cr) - DLG-related recoveries')
label(ws, 46, 'Management overlay retained (Rs Cr, as of both Mar-26 and Jun-26)')
put(ws, 'E44', 68); put(ws, 'E45', -29); put(ws, 'E46', 66)
note(ws, 47, 'Aviom Housing exposure "more than adequately provided" (~75%); Kinara Capital exposure fully resolved/securitised, no residual exposure [Q1FY27 Call Transcript p.14]. Source: data extract Section 4d.')

section(ws, 49, '7. Q1FY27A Actual Reference (most recent disclosed quarter, Jun-26)')
label(ws, 50, 'Gross Stage 3 (%)')
label(ws, 51, 'Net Stage 3 (%)')
label(ws, 52, 'Stage 3 Coverage / PCR (%)')
put(ws, 'B50', 0.0144, numfmt=PCTFMT); put(ws, 'B51', 0.0053, numfmt=PCTFMT); put(ws, 'B52', 0.485, numfmt=PCTFMT)
note(ws, 53, 'Reference only, not a live formula input - shown for comparison against the FY2027E-30E modeled trajectory (Section 1 note explains why the multi-year forecast is not a naive extrapolation of this single quarter).')

wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("Asset Quality sheet written.")

###############################################################################
# Capital Adequacy sheet
###############################################################################
ws = new_sheet('Capital Adequacy')
set_title(ws, 'CAPITAL ADEQUACY (RBI Scale-Based Regulation, Standalone)')
set_years(ws, 3, ALLC, YALL)

section(ws, 4, '1. Capital Base (real audited actuals, FY23A-26A)')
label(ws, 5, 'Tier I Capital (Rs Cr)')
label(ws, 6, 'Tier II Capital (Rs Cr)')
label(ws, 7, 'Total Capital (Rs Cr)', bold=True)
hist_t1 = [1819.03, 2057.82, 3219.19, 3513.73]
hist_t2 = [56.20, 21.53, 170.86, 154.29]
for c, v in zip(HIST, hist_t1): put(ws, f'{c}5', v)
for c, v in zip(HIST, hist_t2): put(ws, f'{c}6', v)
for c in ALLC:
    put(ws, f'{c}7', f'={c}5+{c}6', 'formula', bold=True)
note(ws, 8, 'Source: audited Standalone Notes "Capital Adequacy Ratio" [AR24 p.180; AR25 p.247; AR26 p.301]. FY27E-30E: Tier I rolls forward as prior + PAT (no dividend, no further equity raise modeled - see BS tab note: management explicitly guided NO equity raise for the next two years, "enough headroom for growth" at CRAR 22.7%/D-E 3.1x vs a 4-4.5x comfort ceiling). Tier II modeled with a small annual increment (row 10).')

label(ws, 10, 'Modeled Annual Tier II Increment (Rs Cr)')
t2_inc = [15, 15, 20, 20, 20]
for c, v in zip(FCST, t2_inc): put(ws, f'{c}10', v)
for c in FCST:
    p = prev_col(c)
    put(ws, f'{c}5', f'={p}5+PL!{c}54', 'formula')
    put(ws, f'{c}6', f'={p}6+{c}10', 'formula')
note(ws, 11, 'Tier II increment: FY26A actual Tier II (Rs154.29 Cr) is a small, non-guided line (subordinated debt instruments) - modeled at a modest Rs15-20 Cr/yr addition, not guided.')

section(ws, 13, '2. Risk Weighted Assets')
label(ws, 14, 'Total Assets (Rs Cr, memo, from BS)')
label(ws, 15, 'RWA / Total Assets Multiplier (x)')
label(ws, 16, 'Risk Weighted Assets (Rs Cr)')
label(ws, 17, 'RWA / Total Assets (%, memo)')
hist_rwa = [9028.61, 11386.83, 13713.02, 16259.31]
for c in ALLC:
    put(ws, f'{c}14', f'=+BS!{c}21', 'formula')
for c, v in zip(HIST, hist_rwa):
    put(ws, f'{c}16', v)
for c in ALLC:
    put(ws, f'{c}17', f'={c}16/{c}14', 'formula', numfmt=PCTFMT)
rwa_mult = [0.97, 0.97, 0.96, 0.96, 0.95]
for c, v in zip(FCST, rwa_mult): put(ws, f'{c}15', v, numfmt='0.00"x"')
for c in FCST:
    put(ws, f'{c}16', f'={c}15*{c}14', 'formula')
note(ws, 18, 'RWA/Total Assets ratio has been remarkably STABLE historically - 98.1% (FY23A), 98.0% (FY24A), 101.4% (FY25A), 97.6% (FY26A) - so, unlike a back-solved/estimated multiplier, FY27E-30E simply continues this real, directly-observed pattern (0.95x-0.97x), with a very mild decline modeled reflecting NAC\'s stated funding/rating diversification and a growing CGFMU-covered (partial sovereign-guarantee, lower-risk-weight) share of the microfinance book - not a guided trajectory, but a low-uncertainty extrapolation of an already-stable historical ratio (contrast with the reference Sammaan model, where this multiplier had to be back-solved from a single data point with much higher uncertainty).')

section(ws, 20, '3. Capital Adequacy Ratios')
label(ws, 21, 'Tier I (%)')
label(ws, 22, 'Tier II (%)')
label(ws, 23, 'CAR / CRAR - Total Capital Adequacy Ratio (%)', bold=True)
for c in ALLC:
    put(ws, f'{c}21', f'={c}5/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}22', f'={c}6/{c}16', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}23', f'={c}21+{c}22', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 24, 'Historical CAR/CRAR (20.77%/18.26%/24.72%/22.56%, FY23A-26A) ties exactly to the audited disclosure. Q1FY27A actual CRAR = 22.71% [Q1FY27 Result Annexure I] - shown as a reference in row 26. RBI minimum CRAR requirement = 15%.')

section(ws, 26, '4. Q1FY27A Reference (most recent disclosed quarter, Jun-26)')
label(ws, 27, 'CRAR (%)')
label(ws, 28, 'Net Worth (Rs Cr)')
put(ws, 'B27', 0.2271, numfmt=PCTFMT); put(ws, 'B28', 4061.37)
note(ws, 29, 'Reference only, not a live formula input.')

wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("Capital Adequacy sheet written.")

###############################################################################
# Quarterly sheet
###############################################################################
QCOLS = ['B','C','D','E','F','G','H','I','J','K']
QLABELS = ['Q4FY24','Q1FY25','Q2FY25','Q3FY25','Q4FY25','Q1FY26','Q2FY26','Q3FY26','Q4FY26','Q1FY27']

ws = new_sheet('Quarterly')
set_title(ws, 'QUARTERLY TREND (Rs Cr) - Consolidated, as company-disclosed (10 quarters, Q4FY24-Q1FY27)')
set_years(ws, 3, QCOLS, QLABELS)
note(ws, 4, 'Source: Consolidated Income Statement + Financial Dupont pages of each quarterly PPT [Q4FY25/Q1FY26/Q2FY26/Q3FY26/Q4FY26/Q1FY27 PPTs - see data extract Section 6 for exact page cites]. Primary reported lines (Interest Income/Expense, Fee&Other Income, Employee/Operating costs, Credit costs, Tax, PAT) are hardcoded as-reported. Net Interest Income, Net Revenue, Total Operating Costs, PPOP and Profit Before Tax ARE live formulas off those primary lines (may show +/-Rs1 Cr rounding vs the headline reported figure, since each source line is independently rounded to the nearest Cr). Asset-quality ratios, capital/leverage ratios, AUM and Balance Sheet detail (previously repeated in a block directly below PAT) were consolidated 28-Aug-2026 (user request: "remove the repetitive data representation") into their own dedicated sections further down this tab (Sections 2, 5, 6 and 7) - see each section\'s own note for sourcing and basis.')

qdata = {
 6:  ('Interest Income (Co.-adjusted, ex fee/commission expense)', [434,481,492,478,519,513,533,602,632,655]),
 7:  ('Interest Expense', [204,209,205,211,198,215,211,231,245,260]),
 9:  ('Fee & Other Income', [35,25,26,21,30,27,21,32,27,22]),
 11: ('Employee Costs', [68,70,72,74,68,76,84,85,85,93]),
 12: ('Operating Costs', [60,51,29,39,53,42,46,53,59,61]),
 15: ('Credit Costs', [24,51,78,81,194,102,92,130,87,110]),
 16: ('Profit/(Loss) on Associates', [0,0,0,0,0,0,0,0,-6,0.3]),
 18: ('Tax Expense', [28,30,37,21,-3,27,30,33,43,39]),
 19: ('Profit After Tax (incl. NCI)', [86,94,96,73,38,78,91,102,133,114]),
 20: ('PAT excl. NCI', [89,93,98,76,38,81,92,101,133,114]),
}
for r, (lab, vals) in qdata.items():
    label(ws, r, lab)
    for c, v in zip(QCOLS, vals):
        if v is None:
            continue
        put(ws, f'{c}{r}', v, numfmt=NUMFMT)

label(ws, 8, 'Net Interest Income', bold=True)
label(ws, 10, 'Net Revenue', bold=True)
label(ws, 13, 'Total Operating Costs', bold=True)
label(ws, 14, 'Pre-Provision Operating Profit (PPOP)', bold=True)
label(ws, 17, 'Profit Before Tax', bold=True)
for c in QCOLS:
    put(ws, f'{c}8', f'={c}6-{c}7', 'formula', bold=True)
    put(ws, f'{c}10', f'={c}8+{c}9', 'formula', bold=True)
    put(ws, f'{c}13', f'={c}11+{c}12', 'formula', bold=True)
    put(ws, f'{c}14', f'={c}10-{c}13', 'formula', bold=True)
    put(ws, f'{c}17', f'={c}14-{c}15+{c}16', 'formula', bold=True)

ws.column_dimensions['A'].width = 50

# QCOLS = ['B','C','D','E','F','G','H','I','J','K'] = Q4FY24..Q1FY27; QNEW = G:K = Q1FY26..Q1FY27
QNEW = ['G', 'H', 'I', 'J', 'K']

# Section 2 - RESTRUCTURED 28-Aug-2026 (user request): consolidates the old top-block CRAR/ROA/ROE/NIM/
# Cost-to-Income rows (previously sitting directly below PAT, duplicating what belongs with the other ratio
# sections further down) together with the Leverage & Margin block added earlier - one home for all
# summary ratios instead of two scattered ones. Basis differs row-by-row - see note 31.
section(ws, 22, '2. Return, Leverage, Margin & Capital Ratios (mixed basis - see note below)')
label(ws, 23, 'CRAR (%, standalone Reg. 52(4))')
label(ws, 24, 'Debt-Equity Ratio (x, standalone Reg. 52(4))')
label(ws, 25, 'Total Debt / Total Assets (x, standalone Reg. 52(4))')
label(ws, 26, 'Net Profit Margin (%, of Total Income, standalone Reg. 52(4))')
label(ws, 27, 'ROA (PAT excl. NCI / avg Total Assets, annualised, Consolidated Dupont)')
label(ws, 28, 'ROE (Consolidated Dupont)')
label(ws, 29, 'NIM (%, of qtly avg Total Assets, Consolidated Dupont)')
label(ws, 30, 'Cost-to-Income Ratio (% as-reported, Consolidated Dupont)')
crar      = {'F': 0.2472, 'G': 0.2555, 'H': 0.2460, 'I': 0.2308, 'J': 0.2256, 'K': 0.2271}
de_ratio  = {'G': 2.66, 'H': 2.80, 'I': 2.94, 'J': 3.13, 'K': 3.05}
debt_ta   = {'G': 0.71, 'H': 0.72, 'I': 0.72, 'J': 0.73, 'K': 0.72}
npm       = {'G': 0.1747, 'H': 0.1653, 'I': 0.1517, 'J': 0.1623, 'K': 0.1581}
roa_q     = dict(zip(QCOLS, [0.032,0.031,0.031,0.024,0.012,0.024,0.026,0.027,0.033,0.027]))
roe_q     = dict(zip(QCOLS, [0.158,0.147,0.127,0.089,0.045,0.093,0.101,0.107,0.140,0.115]))
nim_q     = dict(zip(QCOLS, [0.082,0.091,0.091,0.084,0.100,0.089,0.093,0.099,0.098,0.093]))
cti_q     = dict(zip(QCOLS, [0.484,0.411,0.322,0.390,0.345,0.364,0.376,0.343,0.350,0.368]))
for c, v in crar.items(): put(ws, f'{c}23', v, numfmt=PCTFMT)
for c, v in de_ratio.items(): put(ws, f'{c}24', v, numfmt='0.00"x"')
for c, v in debt_ta.items(): put(ws, f'{c}25', v, numfmt='0.00"x"')
for c, v in npm.items(): put(ws, f'{c}26', v, numfmt=PCTFMT)
for c, v in roa_q.items(): put(ws, f'{c}27', v, numfmt=PCTFMT)
for c, v in roe_q.items(): put(ws, f'{c}28', v, numfmt=PCTFMT)
for c, v in nim_q.items(): put(ws, f'{c}29', v, numfmt=PCTFMT)
for c, v in cti_q.items(): put(ws, f'{c}30', v, numfmt=PCTFMT)
note(ws, 31, 'Rows 23-26 are STANDALONE Regulation 52(4) Annexure I ratios (a narrower legal entity than the Consolidated P&L above) - [Q4FY25 through Q1FY27 Result Annexure I]; Debt-Equity/Total-Debt-to-Assets/Net-Profit-Margin only go back to Q1FY26 (not sourced further back). Rows 27-30 are Consolidated Financial-Dupont-basis ratios (quarterly-average Total Assets) - [each quarter\'s PPT, Financial Dupont page], full 10-quarter history. The two groups use different legal-entity and averaging bases and will not exactly reconcile to each other or to ratios computed elsewhere on this tab (e.g. NIM here vs the company-disclosed quarterly NIM in Section 3 below) - same "distinct, not force-reconciled" convention used throughout this model.')

section(ws, 33, '3. Portfolio Yield & Cost of Funds (%, company-disclosed, quarterly - Q1FY26-Q1FY27 only)')
label(ws, 34, 'Portfolio Yield (%, company-disclosed)')
label(ws, 35, 'Cost of Funds (%, company-disclosed)')
port_yield = [0.162, 0.163, 0.165, 0.171, 0.170]
cof_disc_q = [0.089, 0.085, 0.085, 0.085, 0.085]
for c, v in zip(QNEW, port_yield): put(ws, f'{c}34', v, numfmt=PCTFMT)
for c, v in zip(QNEW, cof_disc_q): put(ws, f'{c}35', v, numfmt=PCTFMT)
note(ws, 36, 'Source: [Q1FY27 PPT, p.33, "Operating Parameters"]. Q3FY26 figures reconstructed from a chart with some positioning ambiguity, cross-checked against the FY26 full-year print (16.5% yield) for plausibility - flagged, not certain to the last decimal. These are a DIFFERENT base than row 29\'s NIM (Financial-Dupont, quarterly-average-Total-Assets basis) - both legitimate, company-disclosed, non-reconciling series, same convention as the annual Portfolio Yield/CoF/NIM figures on the Segment Profile tab (Section 9).')

section(ws, 38, '4. Gross Transaction Value (Rs Cr, quarterly - Q1FY26-Q1FY27 only)')
label(ws, 39, 'Gross Transaction Value (GTV, Rs Cr)')
gtv_q = [7352, 8757, 10490, 10618, 8595]
for c, v in zip(QNEW, gtv_q): put(ws, f'{c}39', v, numfmt=NUMFMT)
note(ws, 40, 'Source: [Q1FY27 PPT, p.33]. GTV is the company\'s own broader "Gross Transaction Value" business metric (originations across the platform, incl. off-book/assigned/placement flow) - NOT the same base as Total AUM or On-Book Loans (Section 6 below); shown as an independent, company-disclosed growth indicator.')

# Section 5 - RESTRUCTURED 28-Aug-2026 (user request): the old top-block "Gross/Net Stage 3 (%, standalone
# regulatory)" rows now sit here, next to the rest of the asset-quality detail they belong with, instead of
# in an unrelated block directly below PAT.
section(ws, 42, '5. Asset Quality - Regulatory Stage-3 Ratios & Stage-wise Portfolio/ECL Detail (mixed basis - see note below)')
label(ws, 43, 'Gross Stage 3 (%, standalone regulatory, Reg. 52(4))')
label(ws, 44, 'Net Stage 3 (%, standalone regulatory, Reg. 52(4))')
label(ws, 45, 'Stage 1 AUM (Rs Cr, On-Book, company-disclosed)')
label(ws, 46, 'Stage 2 AUM (Rs Cr)')
label(ws, 47, 'Stage 3 AUM (Rs Cr)')
label(ws, 48, 'Stage 1 (%, of On-Book AUM)')
label(ws, 49, 'Stage 2 (%, of On-Book AUM)')
label(ws, 50, 'Stage 3 (%, of On-Book AUM)')
label(ws, 51, 'Stage 1 ECL Provision (Rs Cr)')
label(ws, 52, 'Stage 2 ECL Provision (Rs Cr)')
label(ws, 53, 'Stage 3 ECL Provision (Rs Cr)')
label(ws, 54, 'Total ECL Provision (Rs Cr)', bold=True)
label(ws, 55, 'Stage 1 Coverage Ratio (%, ECL / Stage 1 AUM)')
label(ws, 56, 'Stage 2 Coverage Ratio (%, ECL / Stage 2 AUM)')
label(ws, 57, 'Stage 3 Coverage Ratio (%, ECL / Stage 3 AUM) = PCR')
label(ws, 58, 'Total ECL / On-Book AUM (%)')
gross_stage3 = {'F': 0.0099, 'G': 0.0121, 'H': 0.0122, 'I': 0.0144, 'J': 0.0134, 'K': 0.0144}
net_stage3   = {'F': 0.0043, 'G': 0.0069, 'H': 0.0059, 'I': 0.0073, 'J': 0.0070, 'K': 0.0053}
for c, v in gross_stage3.items(): put(ws, f'{c}43', v, numfmt=PCTFMT)
for c, v in net_stage3.items(): put(ws, f'{c}44', v, numfmt=PCTFMT)
stage_data = {
    45: [12141, 13031, 13905, 15424, 15756],
    46: [263, 359, 261, 232, 264],
    47: [151, 163, 205, 194, 162],
    48: [0.967, 0.962, 0.968, 0.973, 0.974],
    49: [0.021, 0.026, 0.018, 0.015, 0.016],
    50: [0.012, 0.012, 0.014, 0.012, 0.010],
    51: [246.5, 252.1, 272.0, 285.3, 335.8],
    52: [89.8, 83.5, 62.3, 27.8, 28.7],
    53: [75.8, 84.6, 100.1, 86.3, 78.8],
    54: [412.1, 420.2, 434.5, 399.3, 443.4],
    55: [0.020, 0.019, 0.020, 0.018, 0.021],
    56: [0.341, 0.233, 0.239, 0.120, 0.109],
    57: [0.502, 0.519, 0.489, 0.445, 0.485],
    58: [0.033, 0.031, 0.030, 0.025, 0.027],
}
for r, vals in stage_data.items():
    fmt = PCTFMT if r in (48, 49, 50, 55, 56, 57, 58) else NUMFMT
    b = (r == 54)
    for c, v in zip(QNEW, vals):
        put(ws, f'{c}{r}', v, numfmt=fmt, bold=b)
note(ws, 59, 'Rows 43-44 (Gross/Net Stage 3 %) are STANDALONE Regulation 52(4) Annexure I ratios [Q4FY25 through Q1FY27 Result Annexure I] - same basis as rows 23-26 in Section 2 above. Rows 45-58 (Stage-wise AUM/ECL/coverage detail) are from [Q4FY26 PPT p.27] (Mar-26 = Q4FY26) and [Q1FY27 PPT p.24] (Jun-25 through Jun-26 = Q1FY26-Q1FY27), "Portfolio Quality" slide, On-Book AUM basis (excludes Assigned/Off-book Assets, ~4-5% of Total AUM) - a DIFFERENT basis than rows 43-44 (company-MIS Portfolio-Quality vs audited Reg. 52(4) Stage-3), so the two groups will not reconcile exactly even though both describe "Stage 3" - same kind of definitional gap flagged throughout this model, not an error. Stage 3 Coverage Ratio (row 57) = PCR shown elsewhere on the Asset Quality tab - independently cross-checked to tie (44.5% Mar-26). The Mar-26/Jun-26 Stage-3-coverage DECLINE vs FY25 (48.9%-61.1% through the year) reflects the reversal of a one-time DLG-related ECL overlay during FY26, not asset-quality deterioration [see data extract Section 4d for the full explanation].')

# Section 6 - RESTRUCTURED 28-Aug-2026 (user request): Total AUM and On-Book Loans (previously in the
# top block) now sit as the headline rows directly above the segment-level AUM breakdown they summarise,
# instead of being duplicated in an unrelated block far above.
section(ws, 61, '6. AUM - Total & by Segment (Rs Cr)')
label(ws, 62, 'Total AUM')
label(ws, 63, 'On-Book Loans (BS)')
label(ws, 64, 'Intermediate Retail (Credit Solutions / wholesale balance-sheet lending)')
label(ws, 65, 'MSME')
label(ws, 66, 'Consumer Finance')
label(ws, 67, 'Rural (Microfinance)')
label(ws, 68, 'Total AUM by Segment (check - ties to row 62 above)', bold=True)
total_aum_q  = {'F': 13634, 'G': 13351, 'H': 14166, 'I': 15121, 'J': 16594, 'K': 16855}
onbook_q     = dict(zip(QCOLS, [9210,9651,10004,9520,10572,10349,10816,11306,12493,13555]))
for c, v in total_aum_q.items(): put(ws, f'{c}62', v, numfmt=NUMFMT)
for c, v in onbook_q.items(): put(ws, f'{c}63', v, numfmt=NUMFMT)
seg_aum_q = {
    64: {'G': 6209, 'J': 6802, 'K': 6089},
    65: {'G': 2687, 'J': 3691, 'K': 3761},
    66: {'G': 3502, 'J': 5092, 'K': 5802},
    67: {'G': 953,  'J': 1009, 'K': 1203},
}
for r, vals in seg_aum_q.items():
    for c, v in vals.items():
        put(ws, f'{c}{r}', v, numfmt=NUMFMT)
for c in ['G', 'J', 'K']:
    put(ws, f'{c}68', f'=SUM({c}64:{c}67)', 'formula', bold=True)
note(ws, 69, 'Total AUM (row 62) and On-Book Loans (row 63): source as in the original Quarterly PPT trend table [see data extract Section 6]. Segment split: Q1FY26 (Jun-25) - MSME/Consumer/Rural from [Q1FY27 PPT p.13-15 charts]; Intermediate Retail is the RESIDUAL (Total AUM minus the other three), same convention the data extract uses for years without a direct tabular IR figure. Q4FY26 (Mar-26) and Q1FY27 (Jun-26) - all four segments directly tabulated [Q4FY26 PPT p.27 / Q1FY27 PPT p.24, "Sector wise asset quality"] and tie exactly to Total AUM (row 62) to the Cr. Q2FY26 (Sep-25) and Q3FY26 (Dec-25) segment splits are NOT disclosed anywhere in the source PPTs - only the aggregate Total AUM (row 62) is available for those two quarters; left blank rather than estimated.')

# Section 7 - RESTRUCTURED 28-Aug-2026 (user request): Net Worth, Borrowings & Debt Securities and Total
# Assets (previously in the top block, full 10-quarter history) now sit as the headline rows directly above
# the granular Consolidated Balance Sheet breakdown, instead of being duplicated in an unrelated block.
section(ws, 71, '7. Balance Sheet (Consolidated, Rs Cr) - headline 10-quarter trend, plus full detail for Q2FY26 & Q4FY26 only')
label(ws, 72, 'Net Worth (BS Equity)')
label(ws, 73, 'Borrowings & Debt Securities')
label(ws, 74, 'Total Assets (Consolidated BS)')
label(ws, 76, 'Cash and Cash Equivalents')
label(ws, 77, 'Bank Balances (other than Cash)')
label(ws, 78, 'Derivative Financial Instruments (Assets)')
label(ws, 79, 'Trade Receivables')
label(ws, 80, 'Loans (Net)')
label(ws, 81, 'Investments')
label(ws, 82, 'Investment in Associates')
label(ws, 83, 'Other Financial Assets')
label(ws, 84, 'Total Financial Assets', bold=True)
label(ws, 85, 'Total Non-Financial Assets')
label(ws, 86, 'TOTAL ASSETS (granular check - ties to row 74 above)', bold=True)
label(ws, 88, 'Derivative Financial Liabilities')
label(ws, 89, 'Trade Payables')
label(ws, 90, 'Debt Securities')
label(ws, 91, 'Borrowings (other than Debt Securities)')
label(ws, 92, 'Other Financial Liabilities')
label(ws, 93, 'Total Financial Liabilities', bold=True)
label(ws, 94, 'Total Non-Financial Liabilities')
label(ws, 95, 'Equity Share Capital')
label(ws, 96, 'Other Equity')
label(ws, 97, 'Equity attributable to Holding Co. Shareholders', bold=True)
label(ws, 98, 'Non-Controlling Interest (NCI)')
label(ws, 99, 'Total Equity', bold=True)
label(ws, 100, 'TOTAL LIABILITIES & EQUITY', bold=True)
label(ws, 101, 'CHECK: Total Assets (row 86) minus Total Liabilities & Equity (row 100)')
networth_q   = dict(zip(QCOLS, [2314,2777,3316,3405,3434,3532,3663,3788,3896,4056]))
borrow_q     = dict(zip(QCOLS, [9048,8971,9271,8593,9860,9422,10331,11200,12258,12440]))
total_assets_q = dict(zip(QCOLS, [11708,12133,12936,12401,13638,13257,14362,15406,16745,17179]))
for c, v in networth_q.items(): put(ws, f'{c}72', v, numfmt=NUMFMT)
for c, v in borrow_q.items(): put(ws, f'{c}73', v, numfmt=NUMFMT)
for c, v in total_assets_q.items(): put(ws, f'{c}74', v, numfmt=NUMFMT)
bs_q = {
    76: {'H': 316.99, 'J': 230.52}, 77: {'H': 252.91, 'J': 266.29}, 78: {'H': 81.56, 'J': 218.36},
    79: {'H': 30.47, 'J': 20.60}, 80: {'H': 10816.41, 'J': 12492.77}, 81: {'H': 2160.84, 'J': 2779.85},
    82: {'H': 247.75, 'J': 163.05}, 83: {'H': 199.75, 'J': 358.52}, 84: {'H': 14106.68, 'J': 16529.96},
    85: {'H': 255.02, 'J': 214.64}, 86: {'H': 14361.70, 'J': 16744.60},
    88: {'H': 0.24, 'J': 0.00}, 89: {'H': 112.26, 'J': 246.84}, 90: {'H': 1526.49, 'J': 1394.36},
    91: {'H': 8804.36, 'J': 10863.98}, 92: {'H': 197.62, 'J': 276.33}, 93: {'H': 10640.97, 'J': 12781.52},
    94: {'H': 54.79, 'J': 62.08}, 95: {'H': 161.57, 'J': 161.57}, 96: {'H': 3501.30, 'J': 3733.99},
    97: {'H': 3662.87, 'J': 3895.56}, 98: {'H': 3.07, 'J': 5.45}, 99: {'H': 3665.94, 'J': 3901.01},
    100: {'H': 14361.70, 'J': 16744.60},
}
for r, vals in bs_q.items():
    b = r in (84, 86, 93, 97, 99, 100)
    for c, v in vals.items():
        put(ws, f'{c}{r}', v, numfmt=NUMFMT, bold=b)
for c in ['H', 'J']:
    put(ws, f'{c}101', f'={c}86-{c}100', 'check')
note(ws, 102, 'Rows 72-74: source as in the original Quarterly PPT trend table [see data extract Section 6], full 10-quarter history. Rows 76-100 (granular breakdown): Q2FY26 (Sep-25) - [Q2FY26 Result, "Statement of unaudited CONSOLIDATED assets and liabilities as at 30 September 2025"], converted from Rs Lakhs to Rs Cr (/100). Q4FY26 (Mar-26) - Consolidated Balance Sheet [AR26, p.340], already in Rs Cr (same figures as the data extract\'s annual Section 2b) - both tie exactly to row 74 above and to 0.00 on the Total-Assets-vs-Total-Liabilities-and-Equity check (row 101). Q1FY26 (Jun-25), Q3FY26 (Dec-25) and Q1FY27 (Jun-26) are quarter-only filings under SEBI Regulation 33/52 - these disclose the Income Statement and Regulation 52(4) ratio annexure only, NOT a full Balance Sheet (confirmed directly from the Q1FY27 Result filing, which has no BS section at all) - only the headline rows 72-74 are available for those three quarters, not the full line-item breakdown. This Consolidated basis matches the convention used elsewhere on this tab; it is NOT identical to the Standalone annual Balance Sheet on the BS tab (see data extract Section 2a vs 2b - the two bases are very close in size for NAC, within ~1% of Total Assets, since the subsidiaries are asset-light).')

wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("Quarterly sheet written.")

###############################################################################
# Ratios sheet
###############################################################################
ws = new_sheet('Ratios')
set_title(ws, 'NORTHERN ARC CAPITAL LIMITED - RATIO ANALYSIS')
_cmp_value = EXISTING_CMP if EXISTING_CMP is not None else 190
put(ws, 'B3', _cmp_value, numfmt=NUMFMT)
ws['A3'] = 'CMP (Rs)'; ws['A3'].font = f_formula()
ws['B3'].font = f_input()
ws['A4'] = ('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10 - every other tab '
            '(PL, BS, Segment Profile, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy) remains in Rs Crore. '
            'Percentages, x-ratios and per-share (Rs) values are unaffected by this unit choice (the x10 cancels out of every ratio).')
ws['A4'].font = f_note()

section(ws, 6, 'Profit & Loss Account (Rs Mn)')
set_years(ws, 6, ALLC, YALL)
plmap = {7:('Interest Income','PL',5), 8:('Finance Costs (Interest Expended)','PL',7),
         9:('Net Interest Income (Co. definition)','PL',9), 11:('Total Income','PL',61),
         12:('Total Operating Expenses (ex Finance Cost & Impairment)','PL',32),
         14:('Provision & Contingency (Impairment)','PL',40), 15:('Profit Before Tax','PL',44),
         16:('Tax','PL',51), 17:('Profit After Tax (PAT)','PL',54)}
for r,(lab,sh,src) in plmap.items():
    label(ws, r, lab, bold=(r==17))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}*10', 'formula', bold=(r==17))
label(ws, 10, 'Non-Interest & Other Income')
label(ws, 13, 'Pre-Provisioning Operating Profit (PPOP)')
for c in ALLC:
    put(ws, f'{c}10', f'={c}11-{c}7', 'formula')
    put(ws, f'{c}13', f'={c}11-{c}8-{c}12', 'formula')

section(ws, 20, 'Balance Sheet (Rs Mn)')
set_years(ws, 20, ALLC, YALL)
bsmap = {21:('Equity Capital',6), 22:('Reserves',8), 23:('Networth',9), 24:('Borrowings',11),
         25:('Other Liabilities & Provisions',12), 26:('Total Liabilities',13), 27:('Investments',17),
         28:('Advances',16), 29:('Fixed Assets',18), 30:('Other Assets',19), 31:('Cash & Bank Balances',20),
         32:('Total Assets',21)}
for r,(lab,src) in bsmap.items():
    label(ws, r, lab, bold=(r in (23,32)))
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+BS!{c}{src}*10', 'formula', bold=(r in (23,32)))

section(ws, 35, 'Growth Matrix - P&L (%, YoY)')
set_years(ws, 35, ALLC, YALL)
for r in [7,8,9,10,11,12,13,14,15,16,17]:
    label(ws, r+29, ws[f'A{r}'].value)
    for c in FCST + ['C','D','E']:
        p = prev_col(c)
        put(ws, f'{c}{r+29}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 49, 'Growth Matrix - Balance Sheet (%, YoY)')
set_years(ws, 49, ALLC, YALL)
for r in [21,22,23,24,25,26,27,28,29,30,31,32]:
    put(ws, f'A{r+29}', ws[f'A{r}'].value)
    ws[f'A{r+29}'].font = f_formula()
    for c in FCST + ['C','D','E']:
        p = prev_col(c)
        put(ws, f'{c}{r+29}', f'=IFERROR({c}{r}/{p}{r}-1,"n/m")', 'formula', numfmt=PCTFMT)

section(ws, 63, 'Asset Quality')
set_years(ws, 63, ALLC, YALL)
label(ws, 64, 'Gross Stage 3 / GNPA (%)')
label(ws, 65, 'Net Stage 3 / NNPA (%)')
label(ws, 66, 'Provision Coverage Ratio, PCR (%)')
label(ws, 67, 'Credit Provisions (Rs Mn)')
label(ws, 68, 'Credit Cost (%, of avg Gross Advances)')
for c in ALLC:
    put(ws, f'{c}64', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}65', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}66', f"=+'Asset Quality'!{c}31", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}67', f"=+'Asset Quality'!{c}36*10", 'formula')
    put(ws, f'{c}68', f"=+'Asset Quality'!{c}41", 'formula', numfmt=PCTFMT)

section(ws, 71, 'Yields / Costs')
set_years(ws, 71, ALLC, YALL)
label(ws, 72, 'Yield on Advances (%, model-implied = Interest Income / Avg Net Advances)')
label(ws, 73, 'Cost of Funds (%, model-implied = Finance Costs / Avg Borrowings)')
label(ws, 74, 'NIM (%) = NII / Average Interest Earning Assets')
label(ws, 75, 'Spread (%) = Yield - Cost of Funds')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}72', f"=+'Segment Profile'!{c}90", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}73', f"=+'Segment Profile'!{c}89", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}74', f'=IFERROR({c}9/(AVERAGE(BS!{p}22,BS!{c}22)*10),"n/a")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}75', f'={c}72-{c}73', 'formula', numfmt=PCTFMT)

section(ws, 78, 'Other Operating Indicators')
set_years(ws, 78, ALLC, YALL)
label(ws, 79, 'Cost to Income Ratio (%, model-computed)')
label(ws, 80, 'Interest Income / Total Income (%)')
label(ws, 81, 'Other Income / Total Income (%)')
label(ws, 82, 'Debt-Equity Ratio (x)')
for c in ALLC:
    put(ws, f'{c}79', f"=+PL!{c}62", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}80', f'={c}7/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}81', f'={c}10/{c}11', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}82', f'={c}24/{c}23', 'formula', numfmt='0.00"x"')

section(ws, 85, 'Capital Adequacy Ratio')
set_years(ws, 85, ALLC, YALL)
label(ws, 86, 'CAR / CRAR (%)')
label(ws, 87, 'Tier I (%)')
label(ws, 88, 'Leverage (x) = Total Assets / Networth')
for c in ALLC:
    put(ws, f'{c}86', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}87', f"=+'Capital Adequacy'!{c}21", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}88', f'={c}32/{c}23', 'formula', numfmt='0.00"x"')

section(ws, 91, 'Valuation Table')
set_years(ws, 91, ALLC, YALL)
label(ws, 92, 'Net Profit (Rs Mn)')
label(ws, 93, 'Shares in Issue (Mn)')
label(ws, 94, 'EPS (Rs)')
label(ws, 95, 'EPS Growth (%)')
label(ws, 96, 'PE (x)')
label(ws, 97, 'Book Value per Share (Rs)')
label(ws, 98, 'P/BV (x)')
label(ws, 99, "Adj Book Value (Rs/share) = (Networth - NNPA) / Shares")
label(ws, 100, 'P/ABV (x)')
label(ws, 101, 'ROAA (%) = PAT / Average Total Assets')
label(ws, 102, 'ROAE (%) = PAT / Average Networth')
label(ws, 103, 'Dividend Yield (%)')
for c in ALLC:
    p = prev_col(c)
    put(ws, f'{c}92', f'={c}17', 'formula')
    put(ws, f'{c}93', f'=+BS!{c}7*10', 'formula')
    put(ws, f'{c}94', f'={c}92/{c}93', 'formula')
    put(ws, f'{c}95', f'=IFERROR({c}94/{p}94-1,"n/m")', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}96', f'=IFERROR($B$3/{c}94,"n.m.")', 'formula')
    put(ws, f'{c}97', f'={c}23/{c}93', 'formula')
    put(ws, f'{c}98', f'=IFERROR($B$3/{c}97,"n.m.")', 'formula')
    put(ws, f'{c}99', f"=({c}23-'Asset Quality'!{c}28*10)/{c}93", 'formula')
    put(ws, f'{c}100', f'=IFERROR($B$3/{c}99,"n.m.")', 'formula')
    if c == 'B':
        put(ws, f'{c}101', f'={c}17/{c}32', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}102', f'={c}17/{c}23', 'formula', numfmt=PCTFMT)
    else:
        put(ws, f'{c}101', f'={c}17/AVERAGE({p}32,{c}32)', 'formula', numfmt=PCTFMT)
        put(ws, f'{c}102', f'={c}17/AVERAGE({p}23,{c}23)', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}103', 0, 'formula', numfmt=PCTFMT)
note(ws, 104, 'CMP (B3) is a manually-entered reference price - not disclosed in any source filing (as expected; not the kind of data company financials carry). It is preserved automatically across model rebuilds (the build script reads it back from the existing file before regenerating), so editing it directly in Excel is safe and will not be lost the next time the model is regenerated. FY23A (col B) ROAA/ROAE use a simple PAT/closing-balance ratio (no prior column exists in this model to average against); FY24A-30E use proper average-of-two-periods ratios. Dividend Yield = 0% throughout (Nil dividend policy, per PL tab).')

section(ws, 106, 'Du Pont Decomposition (%, of Average Total Assets)')
set_years(ws, 106, ALLC, YALL)
label(ws, 107, 'Yield on Assets')
label(ws, 108, 'Less: Cost of Assets')
label(ws, 109, 'Net Interest Margin')
label(ws, 110, 'Add: Other Income')
label(ws, 111, 'Less: Operating Expenses')
label(ws, 112, 'Less: Provisions')
label(ws, 113, 'PBT Margin')
label(ws, 114, 'Less: Tax')
label(ws, 115, 'ROAA (tie-out vs Valuation Table)')
label(ws, 116, 'Leverage / Equity Multiplier (x) = Avg Total Assets / Avg Networth')
label(ws, 117, 'ROAE (%) = ROAA x Leverage', bold=True)
for c in ALLC:
    p = prev_col(c)
    base = f'AVERAGE({p}32,{c}32)' if c != 'B' else f'{c}32'
    basenw = f'AVERAGE({p}23,{c}23)' if c != 'B' else f'{c}23'
    put(ws, f'{c}107', f'={c}7/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}108', f'={c}8/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}109', f'={c}107-{c}108', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}110', f'={c}10/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}111', f'={c}12/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}112', f'={c}14/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}113', f'={c}109+{c}110-{c}111-{c}112', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}114', f'={c}16/{base}', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}115', f'={c}113-{c}114', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}116', f'={base}/{basenw}', 'formula', numfmt='0.00"x"')
    put(ws, f'{c}117', f'={c}115*{c}116', 'formula', numfmt=PCTFMT, bold=True)
note(ws, 118, 'ROAA here (row 115) may differ slightly (rounding) from the Valuation Table\'s directly-computed ROAA (row 101) - the latter divides PAT by average Total Assets directly, this decomposition sums each P&L line/avg-assets separately. ROAE below (row 117 = ROAA x Leverage) is the completed Du Pont chain and should tie closely to the Valuation Table\'s ROAE (row 102) - both express the same identity (PAT/Average Networth) via different paths.')

section(ws, 120, 'Reference - Management FY2027E Guidance (Q1FY27 Call, 27-Jul-2026) - NOT model inputs')
label(ws, 121, 'Blended Credit Cost')
label(ws, 122, 'ROA Target')
label(ws, 123, 'NIM Target')
label(ws, 124, 'AUM / Overall Growth Target')
label(ws, 125, 'Cost of Funds')
label(ws, 126, 'Opex Ratio (of average assets, company KPI basis)')
label(ws, 127, 'Equity Raise Plan')
ref = {121:'2.6% - 2.7%', 122:'Close to 3% (from 2.7% Q1FY27A, 2.8% FY26A)', 123:'9.5% by Q2FY27, ~10% by FY27E-end',
       124:'22% - 23% p.a.', 125:'~8.5% - 8.6%, range-bound', 126:'~3.6%', 127:'None planned for next 2 years'}
for r, v in ref.items():
    put(ws, f'B{r}', v, numfmt='General')
note(ws, 128, 'This model\'s own FY27E output (see Executive Summary): ROA ~2.4% (vs "close to 3%" target - a real, flagged gap, not a modeling error, similar in spirit to how a comparable model for Sammaan Capital flagged its own output against management\'s 5-year targets), CAR/CRAR ~21%+ (comfortably above the 15% RBI minimum and consistent with "no equity raise for 2 years"). Source: [Q1FY27 Call Transcript, 27-Jul-2026 - see data extract Section 7c for full quotes/page references].')

wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("Ratios sheet written.")

###############################################################################
# Story in Chart sheet - added 15-Sep-2026, user request: "add another tab ...
# make Story in Chart like the sample model i.e. Equitas Small Finance Bank - Model"
# Mirrors that reference model's layout (a small 1-3 row live-linked data block
# immediately followed by its chart, repeated down the sheet) and its exact
# chart-type recipe per metric (established by inspecting the reference file's
# underlying chart XML - which rows are plotted as bars vs lines, and which are
# combined on a shared chart with a secondary axis vs plotted as separate
# single-line charts) - reproduced here with NAC's own live model figures
# (FY23A-FY30E, Rs Cr, matching every other tab's convention) rather than the
# reference file's own (Equitas, Rs bn) numbers.
###############################################################################
ws = new_sheet('Story in Chart')
set_title(ws, 'NORTHERN ARC CAPITAL - STORY IN CHART (Rs Bn unless stated) - live-linked to PL / Ratios / Asset Quality / Capital Adequacy')
set_years(ws, 3, ALLC, YALL)
note(ws, 4, 'Every data row below is a LIVE FORMULA pulling from the PL/Ratios/Asset Quality/Capital Adequacy tabs - nothing is hardcoded on this sheet, so it updates automatically with any change elsewhere in the model. Absolute-Rs rows (NII, Non-Interest Income, Provisions, PAT) are divided by 100 inline to show Rs Bn instead of the Rs Cr used everywhere else in this model (user request, 15-Sep-2026) - matching the reference model\'s own "Rs bn" convention; %/ratio rows are unaffected. Layout mirrors the reference model ("Equitas Small Finance Bank - Model.xlsx", tab "Story in Chart"): a small data block immediately followed by its chart, repeated down the sheet, using the same chart-type pairing per metric (bar+line combo where the reference model uses one, single or dual line where it uses that) - adapted to NAC\'s own line items and FY23A-FY30E horizon rather than Equitas\'s own figures.')

def _cats(ws):
    return Reference(ws, min_col=2, max_col=7, min_row=3, max_row=3)

def _combo_chart(ws, bar_row, line_row, title, anchor, bar_ytitle, line_ytitle):
    bc = BarChart()
    bc.type = "col"
    bc.add_data(Reference(ws, min_col=1, max_col=7, min_row=bar_row, max_row=bar_row), titles_from_data=True, from_rows=True)
    _style_bar_series(bc.series[0])
    _style_axis(bc.x_axis, line_visible=True, axpos='b')
    _style_axis(bc.y_axis, line_visible=False, axpos='l')
    bc.y_axis.numFmt = '0.0'
    _set_str_categories(bc, ws)
    lc = LineChart()
    lc.add_data(Reference(ws, min_col=1, max_col=7, min_row=line_row, max_row=line_row), titles_from_data=True, from_rows=True)
    lc.y_axis.axId = 200
    _style_line_series(lc.series[0], CLR_LINE2)
    _style_axis(lc.y_axis, line_visible=False, tick_out=True, axpos='r')
    lc.y_axis.numFmt = '0.0%'
    _set_str_categories(lc, ws)
    bc.y_axis.crosses = "max"
    bc += lc
    _style_chart_frame(bc)
    ws.add_chart(bc, anchor)

def _bar_chart(ws, row, title, anchor, ytitle):
    bc = BarChart()
    bc.type = "col"
    bc.add_data(Reference(ws, min_col=1, max_col=7, min_row=row, max_row=row), titles_from_data=True, from_rows=True)
    _style_bar_series(bc.series[0])
    _style_axis(bc.x_axis, line_visible=True, axpos='b')
    _style_axis(bc.y_axis, line_visible=False, axpos='l')
    _set_str_categories(bc, ws)
    _style_chart_frame(bc)
    ws.add_chart(bc, anchor)

def _line_chart(ws, rows, title, anchor, ytitle):
    lc = LineChart()
    colors = [CLR_BAR, CLR_LINE2]
    for i, r in enumerate(rows):
        lc.add_data(Reference(ws, min_col=1, max_col=7, min_row=r, max_row=r), titles_from_data=True, from_rows=True)
    for i, s in enumerate(lc.series):
        _style_line_series(s, colors[i % len(colors)])
    _style_axis(lc.x_axis, line_visible=True, axpos='b')
    _style_axis(lc.y_axis, line_visible=False, axpos='l')
    _set_str_categories(lc, ws)
    _style_chart_frame(lc)
    ws.add_chart(lc, anchor)

# Block 1 - NII (bar) + NIM (line, combo)
label(ws, 6, 'Net Interest Income (Rs Bn)')
label(ws, 7, 'NIM (%)')
for c in ALLC:
    put(ws, f'{c}6', f"=+PL!{c}9/100", 'formula')
    put(ws, f'{c}7', f"=+Ratios!{c}74", 'formula', numfmt=PCTFMT)
_combo_chart(ws, 6, 7, 'Net Interest Income & NIM', 'B9', 'Rs Bn', '%')

# Block 2 - Non-Interest Income (bar) + % of Total Income (line, combo)
label(ws, 28, 'Non-Interest & Other Income (Rs Bn)')
label(ws, 29, '% of Total Income')
for c in ALLC:
    put(ws, f'{c}28', f"=+PL!{c}21/100", 'formula')
    put(ws, f'{c}29', f"=IFERROR(PL!{c}21/PL!{c}61,\"n/a\")", 'formula', numfmt=PCTFMT)
_combo_chart(ws, 28, 29, 'Non-Interest Income & % of Total Income', 'B31', 'Rs Bn', '%')

# Block 3 - Cost to Income (single line)
label(ws, 50, 'Cost to Income Ratio (%)')
for c in ALLC:
    put(ws, f'{c}50', f"=+PL!{c}34", 'formula', numfmt=PCTFMT)
_line_chart(ws, [50], 'Cost to Income Ratio', 'B52', '%')

# Block 4 - Cost to Average Assets (single line)
label(ws, 71, 'Cost to Average Assets Ratio (%)')
for c in ALLC:
    put(ws, f'{c}71', f"=+PL!{c}35", 'formula', numfmt=PCTFMT)
_line_chart(ws, [71], 'Cost to Average Assets Ratio', 'B73', '%')

# Block 5 - Provisions (bar) + Credit Cost (line, combo)
label(ws, 92, 'Provisions & Contingencies (Rs Bn)')
label(ws, 93, 'Credit Cost (%)')
for c in ALLC:
    put(ws, f'{c}92', f"=+PL!{c}40/100", 'formula')
    put(ws, f'{c}93', f"=+PL!{c}42", 'formula', numfmt=PCTFMT)
_combo_chart(ws, 92, 93, 'Provisions & Credit Cost', 'B95', 'Rs Bn', '%')

# Block 6 - PAT (bar), ROA (line), ROE (line) - three separate charts side by side, matching the
# reference model's own layout (PAT plotted alone, with ROA/ROE as two further single-line charts
# placed beside it rather than combined onto the PAT chart).
label(ws, 114, 'Profit After Tax (Rs Bn)')
label(ws, 115, 'ROA (%)')
label(ws, 116, 'ROE (%)')
for c in ALLC:
    put(ws, f'{c}114', f"=+PL!{c}54/100", 'formula')
    put(ws, f'{c}115', f"=+Ratios!{c}101", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}116', f"=+Ratios!{c}102", 'formula', numfmt=PCTFMT)
_bar_chart(ws, 114, 'Profit After Tax', 'B118', 'Rs Bn')
_line_chart(ws, [115], 'ROA', 'K118', '%')
_line_chart(ws, [116], 'ROE', 'T118', '%')

# Block 7 - GNPA % + NNPA % (dual line, same chart)
label(ws, 137, 'GNPA (%)')
label(ws, 138, 'NNPA (%)')
for c in ALLC:
    put(ws, f'{c}137', f"=+'Asset Quality'!{c}29", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}138', f"=+'Asset Quality'!{c}30", 'formula', numfmt=PCTFMT)
_line_chart(ws, [137, 138], 'GNPA & NNPA', 'B140', '%')

# Block 8 - CRAR % + Tier I % (dual line, same chart)
label(ws, 159, 'CRAR (%)')
label(ws, 160, 'Tier I (%)')
for c in ALLC:
    put(ws, f'{c}159', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}160', f"=+'Capital Adequacy'!{c}21", 'formula', numfmt=PCTFMT)
_line_chart(ws, [159, 160], 'CRAR & Tier I', 'B162', '%')

# Block 9 - RWA / Total Assets (single line)
label(ws, 181, 'RWA / Total Assets (%)')
for c in ALLC:
    put(ws, f'{c}181', f"=+'Capital Adequacy'!{c}17", 'formula', numfmt=PCTFMT)
_line_chart(ws, [181], 'RWA / Total Assets', 'B183', '%')

# Block 10 - Net Revenue growth % + Total Opex growth % (dual line, same chart)
label(ws, 202, 'Net Revenue Growth (%, YoY)')
label(ws, 203, 'Total Opex Growth (%, YoY)')
for c in ALLC:
    put(ws, f'{c}202', f"=+PL!{c}25", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}203', f"=+PL!{c}33", 'formula', numfmt=PCTFMT)
_line_chart(ws, [202, 203], 'Net Revenue Growth & Opex Growth (YoY)', 'B205', '%')

wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("Story in Chart sheet written.")

###############################################################################
# Segment-wise Charts sheet - added 15-Sep-2026, user request: "add a Segment-
# wise Charts tab too" (following the "Story in Chart" tab, same reference
# model). The reference file's own "Segment wise Charts" tab (Equitas, by loan
# PRODUCT - Micro Finance/SBL/Housing/Agri/Vehicle/MSE/NBFC/Others) turned out to
# hold only data blocks (value / YoY% / % of Gross Advances per product, plus a
# "Loan Book Mix" % block) with NO actual chart objects embedded in that file -
# confirmed by inspecting its drawing relationships directly (none exist for
# that sheet). So this tab is built as an equivalent DATA+CHART structure using
# NAC's own four real AUM segments (Intermediate Retail, MSME, Consumer Finance,
# Rural, from the Segment Profile tab) rather than a literal copy of an empty
# shell - value+YoY-growth combo chart per segment, then one stacked chart
# showing the AUM mix shift across all four.
###############################################################################
ws = new_sheet('Segment-wise Charts')
set_title(ws, 'NORTHERN ARC CAPITAL - SEGMENT-WISE CHARTS (Rs Bn unless stated) - live-linked to Segment Profile')
set_years(ws, 3, ALLC, YALL)
note(ws, 4, 'Every data row below is a LIVE FORMULA pulling from the Segment Profile tab - nothing hardcoded here. AUM rows are divided by 100 inline to show Rs Bn instead of the Rs Cr used everywhere else in this model (user request, 15-Sep-2026) - matching the reference model\'s own "Rs bn" convention; %/growth rows are unaffected. Layout follows the same "value block + chart directly below" convention as the Story in Chart tab, one block for Total AUM and one for each of NAC\'s four real AUM segments (Intermediate Retail, MSME, Consumer Finance, Rural), plus a final stacked chart showing how the AUM mix shifts across the forecast. The reference model\'s own "Segment wise Charts" tab (by loan product, not applicable to NAC\'s segment set) held only data blocks with no chart objects actually embedded in that file - this tab reproduces the intent (segment-wise AUM/growth/mix storytelling) with NAC\'s own segments and adds the charts.')

def _stacked_chart(ws, rows, title, anchor, ytitle):
    bc = BarChart()
    bc.type = "col"
    bc.grouping = "stacked"
    bc.overlap = 100
    for r in rows:
        bc.add_data(Reference(ws, min_col=1, max_col=7, min_row=r, max_row=r), titles_from_data=True, from_rows=True)
    for i, s in enumerate(bc.series):
        s.graphicalProperties = GraphicalProperties(solidFill=STACK_COLORS[i % len(STACK_COLORS)])
        s.graphicalProperties.line.noFill = True
        _style_dlbls(s, "ctr", numfmt='0.0%')
    _style_axis(bc.x_axis, line_visible=True, axpos='b')
    _style_axis(bc.y_axis, line_visible=False, axpos='l')
    _set_str_categories(bc, ws)
    _style_chart_frame(bc)
    bc.height, bc.width = 9, 18
    ws.add_chart(bc, anchor)

# Total AUM (bar) + YoY Growth (line, combo)
label(ws, 6, 'Total AUM (Rs Bn)')
label(ws, 7, 'Total AUM Growth (%, YoY)')
for c in ALLC:
    put(ws, f'{c}6', f"=+'Segment Profile'!{c}9/100", 'formula')
    put(ws, f'{c}7', f"=+'Segment Profile'!{c}17", 'formula', numfmt=PCTFMT)
_combo_chart(ws, 6, 7, 'Total AUM & Growth', 'B9', 'Rs Bn', '%')

# Intermediate Retail
label(ws, 28, 'Intermediate Retail AUM (Rs Bn)')
label(ws, 29, 'Intermediate Retail Growth (%, YoY)')
label(ws, 30, 'Intermediate Retail (%, of Total AUM)')
for c in ALLC:
    put(ws, f'{c}28', f"=+'Segment Profile'!{c}5/100", 'formula')
    put(ws, f'{c}29', f"=+'Segment Profile'!{c}13", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}30', f"=+'Segment Profile'!{c}21", 'formula', numfmt=PCTFMT)
_combo_chart(ws, 28, 29, 'Intermediate Retail AUM & Growth', 'B32', 'Rs Bn', '%')

# MSME
label(ws, 52, 'MSME AUM (Rs Bn)')
label(ws, 53, 'MSME Growth (%, YoY)')
label(ws, 54, 'MSME (%, of Total AUM)')
for c in ALLC:
    put(ws, f'{c}52', f"=+'Segment Profile'!{c}6/100", 'formula')
    put(ws, f'{c}53', f"=+'Segment Profile'!{c}14", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}54', f"=+'Segment Profile'!{c}22", 'formula', numfmt=PCTFMT)
_combo_chart(ws, 52, 53, 'MSME AUM & Growth', 'B56', 'Rs Bn', '%')

# Consumer Finance
label(ws, 76, 'Consumer Finance AUM (Rs Bn)')
label(ws, 77, 'Consumer Finance Growth (%, YoY)')
label(ws, 78, 'Consumer Finance (%, of Total AUM)')
for c in ALLC:
    put(ws, f'{c}76', f"=+'Segment Profile'!{c}7/100", 'formula')
    put(ws, f'{c}77', f"=+'Segment Profile'!{c}15", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}78', f"=+'Segment Profile'!{c}23", 'formula', numfmt=PCTFMT)
_combo_chart(ws, 76, 77, 'Consumer Finance AUM & Growth', 'B80', 'Rs Bn', '%')

# Rural (Microfinance)
label(ws, 100, 'Rural (Microfinance) AUM (Rs Bn)')
label(ws, 101, 'Rural Growth (%, YoY)')
label(ws, 102, 'Rural (%, of Total AUM)')
for c in ALLC:
    put(ws, f'{c}100', f"=+'Segment Profile'!{c}8/100", 'formula')
    put(ws, f'{c}101', f"=+'Segment Profile'!{c}16", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}102', f"=+'Segment Profile'!{c}24", 'formula', numfmt=PCTFMT)
_combo_chart(ws, 100, 101, 'Rural (Microfinance) AUM & Growth', 'B104', 'Rs Bn', '%')

# AUM Mix by Segment - stacked chart across all four segments (equivalent to the reference
# model's "Loan Book Mix" block)
section(ws, 124, 'AUM Mix by Segment (%, of Total AUM)')
label(ws, 125, 'Intermediate Retail (%)')
label(ws, 126, 'MSME (%)')
label(ws, 127, 'Consumer Finance (%)')
label(ws, 128, 'Rural (%)')
for c in ALLC:
    put(ws, f'{c}125', f"=+{c}30", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}126', f"=+{c}54", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}127', f"=+{c}78", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}128', f"=+{c}102", 'formula', numfmt=PCTFMT)
note(ws, 129, 'Same mix %s already shown alongside each segment\'s own block above (rows 30/54/78/102) - repeated together here purely so the stacked chart below can plot all four in one view. Each column should sum to ~100%.')
_stacked_chart(ws, [125, 126, 127, 128], 'AUM Mix by Segment', 'B131', '%')

wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("Segment-wise Charts sheet written.")

###############################################################################
# Executive Summary sheet
###############################################################################
ws = new_sheet('Executive Summary')
set_title(ws, 'NORTHERN ARC CAPITAL LIMITED - FINANCIAL MODEL EXECUTIVE SUMMARY')
ws['A3'] = ('An independently-built financial model for Northern Arc Capital Limited (NSE: NORTHARC / BSE: 544260), '
            'mirroring the structure/methodology of a companion model built for Sammaan Capital Limited. Built 25-Aug-2026 '
            'from 3 Annual Reports (FY24-26), 6 quarterly results + 6 quarterly investor presentations, and the Q1FY27 '
            'earnings call transcript - see NAC_Financial_Data_Extract.md in the project folder for full sourcing.')
ws['A3'].font = f_note()

section(ws, 5, '1. Key Guidance & Strategic Snapshot (source: Q1FY27 Call, 27-Jul-2026)')
ws['B6'] = 'Current Status (Q1FY27A)'
ws['B6'].font = f_yearhdr(); ws['B6'].fill = fill_hdr; ws['B6'].alignment = Alignment(horizontal='center')
ws.column_dimensions['B'].width = 30
guid = {
 7: ('Credit Rating (Bank Facilities)', 'ICRA / IND AA- (Stable) since 2015'),
 8: ('Blended Credit Cost (FY27E guidance)', '2.6% - 2.7%'),
 9: ('ROA (Q1FY27A actual / FY27E target)', '2.7% / close to 3%'),
 10:('NIM (Q1FY27A actual / FY27E target)', '9.3% / ~10% by FY27E-end'),
 11:('CRAR (Q1FY27A actual)', '22.71%'),
 12:('AUM Growth Target', '22% - 23% p.a.'),
 13:('D2C (Retail) Mix of Total AUM', '64% (Q1FY27A, up from 59% FY26A)'),
 14:('Equity Raise Plan', 'None planned for the next 2 years'),
 15:('Branch Network', '430 branches; +50-60 planned in FY27E'),
}
for r,(lab,val) in guid.items():
    label(ws, r, lab)
    ws[f'B{r}'] = val; ws[f'B{r}'].font = f_input()

section(ws, 17, "2. This Model's Output Summary (live-linked)")
set_years(ws, 18, ALLC, YALL)
outmap = {19:('Total Income (Rs Cr)','PL',61), 20:('PAT (Rs Cr)','PL',54), 21:('Net Worth (Rs Cr)','BS',9),
          22:('Total Assets (Rs Cr)','BS',21), 23:('Advances / Loan Book (Rs Cr)','BS',16)}
for r,(lab,sh,src) in outmap.items():
    label(ws, r, lab)
    for c in ALLC:
        put(ws, f'{c}{r}', f'=+{sh}!{c}{src}', 'formula')
label(ws, 24, 'Total AUM (Rs Cr, MIS basis)')
label(ws, 25, 'ROAE / ROE (%)')
label(ws, 26, 'ROAA / ROA (%)')
label(ws, 27, 'NIM (%)')
label(ws, 28, 'CAR / CRAR (%)')
label(ws, 29, 'EPS (Rs)', bold=True)
for c in ALLC:
    da = PLDA.get(c)
    if c == 'E':
        put(ws, f'{c}24', "='Disbursement-AUM'!B7", 'formula')
    elif da:
        put(ws, f'{c}24', f"='Disbursement-AUM'!{da}7", 'formula')
    put(ws, f'{c}25', f'=+Ratios!{c}102', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}26', f'=+Ratios!{c}101', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}27', f'=+Ratios!{c}74', 'formula', numfmt=PCTFMT)
    put(ws, f'{c}28', f"=+'Capital Adequacy'!{c}23", 'formula', numfmt=PCTFMT)
    put(ws, f'{c}29', f'=+Ratios!{c}94', 'formula', bold=True)

section(ws, 31, '3. Tab Map')
tabmap = {
 32: ('Ratios', 'Full ratio suite - P&L/BS growth matrices, Asset Quality, Yields/Costs, Capital Adequacy, Valuation Table, Du Pont, and management-guidance reference block.'),
 33: ('Segment Profile', 'AUM mix by segment (Intermediate Retail/MSME/Consumer/Rural, non-GAAP MIS), sector-wise asset quality/credit cost, Cost of Funds & Yield build (the LIVE drivers behind PL Interest Income/Finance Costs).'),
 34: ('PL', 'Full audited Standalone Ind-AS P&L, FY2023A-26A actual + FY2027E-30E forecast, every line individually driven.'),
 35: ('BS', 'Full Standalone Balance Sheet with Cash as the deliberate balancing item (CHECK row ties to exactly 0.00 every forecast year) + capital-structure/credit-rating/borrowing-mix memos.'),
 36: ('Disbursement-AUM', 'Total AUM build (On-Book + Assigned), GTV/disbursement history, Capital Markets/Fund-Management fee-business memo (Placements, AltiFi, Performing Credit Funds).'),
 37: ('Quarterly', '10 quarters (Q4FY24-Q1FY27) of company-disclosed Consolidated quarterly trend data.'),
 38: ('Asset Quality', 'Stage 1/2/3 ECL model anchored to real Mar-26 stage-wise disclosure, GNPA/NNPA, bottom-up-vs-top-down provision cross-check.'),
 39: ('Capital Adequacy', 'Tier I/Tier II/RWA/CRAR roll-forward - anchored to 4 full years of REAL audited Capital Adequacy Ratio disclosures (a stronger footing than a back-solved estimate).'),
}
for r,(lab,desc) in tabmap.items():
    ws[f'A{r}'] = lab; ws[f'A{r}'].font = Font(name="Arial", size=10, bold=True)
    ws[f'B{r}'] = desc; ws[f'B{r}'].font = f_note()
    ws.merge_cells(f'B{r}:I{r}')
    ws.row_dimensions[r].height = 30

note(ws, 41, 'Model built 25-Aug-2026 from local source PDFs only (no figures fabricated or estimated beyond clearly-labeled modeled/glide-path assumptions, each documented on its own tab). Every forecast driver is either (a) directly anchored to management\'s explicit Q1FY27 guidance, (b) calibrated to the company\'s own real historical ratios, or (c) a clearly-flagged modeled judgement call where no guidance/historical anchor exists. BS!CHECK ties to exactly 0.00 for all FY2027E-30E columns (verified via the `formulas` Python engine, a genuine Excel-formula-evaluation engine - not a hand-rebuilt shadow model). Open once in real Excel to confirm a clean recalculation before external use.')

wb.save("Northern Arc Capital - New Financial Model.xlsx")
# Reorder tabs to match convention: Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly, Asset Quality, Capital Adequacy
order = ['Executive Summary','Ratios','Segment Profile','PL','BS','Disbursement-AUM','Quarterly','Asset Quality','Capital Adequacy','Story in Chart','Segment-wise Charts']
wb._sheets = [wb[name] for name in order]
wb.save("Northern Arc Capital - New Financial Model.xlsx")
print("Executive Summary sheet written. Final tab order:", wb.sheetnames)
