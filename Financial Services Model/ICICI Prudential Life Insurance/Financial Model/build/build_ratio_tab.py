# -*- coding: utf-8 -*-
"""Rebuild 'Summary' as the final reporting/valuation tab - the life-insurer equivalent of the
NBFC-model 'Ratio' tab (P&L / BS / Growth Matrices / Yields-Costs / Asset Quality / Capital
Adequacy / Valuation Table / Du Pont), not an "Executive Summary" narrative. FY22A-FY30E.

Layout notes (per user instruction - do not change):
- Main table lives in columns A:J.
- The Valuation Snapshot (CMP/Target/View) is a SIDE PANEL in columns Q:S, not stacked above
  the main table.
- Each section has ONE header row: section title in col A + the FY22A..FY30E year labels in
  the SAME row (not two separate rows).
- In the Valuation Table section, the order is: PAT -> No. of Shares (memo) -> Basic EPS -> ...
"""
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter, column_index_from_string

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
while 'Summary' in wb.sheetnames:
    del wb['Summary']
ws = wb.create_sheet('Summary', 2)

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
RATING_FILL = PatternFill('solid', fgColor='C6E0B4')
INPUT_FILL = PatternFill('solid', fgColor='FFF2CC')
BOLD = Font(bold=True)
BIGBOLD = Font(bold=True, size=14)
WHITE_BOLD = Font(bold=True, color='FFFFFF')
GREY_ITALIC = Font(italic=True, size=9, color='808080')
NUM_FMT = '#,##0'
RATIO_FMT = '0.0%'
RS_FMT = '0.00'
X_FMT = '0.00"x"'

YEAR_LABELS = ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
COLS = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J']


def prev_col(col):
    return get_column_letter(column_index_from_string(col) - 1)


def section_header(row_, title):
    """One row: section title in A, year labels in B:J, all styled as a header band."""
    c = ws.cell(row=row_, column=1, value=title)
    c.font = WHITE_BOLD
    c.fill = HEADER_FILL
    for j, yl in enumerate(YEAR_LABELS):
        c2 = ws.cell(row=row_, column=2 + j, value=yl)
        c2.font = WHITE_BOLD
        c2.fill = HEADER_FILL


ws['A2'] = "=+'P&L BS'!A2"
ws['A2'].font = BIGBOLD

row = 4


def data_row(label, formula_tpl, fmt=NUM_FMT, bold=False, needs_prev=False):
    global row
    ws.cell(row=row, column=1, value=label)
    if bold:
        ws.cell(row=row, column=1).font = BOLD
    for col in COLS:
        f = formula_tpl.replace('{c}', col)
        if needs_prev:
            if col == 'B':
                ws[f'{col}{row}'] = None
                continue
            f = f.replace('{p}', prev_col(col))
        cell = ws[f'{col}{row}']
        cell.value = f
        cell.number_format = fmt
        if bold:
            cell.font = BOLD
    row += 1


def value_row(label, values5, fmt=RATIO_FMT):
    global row
    ws.cell(row=row, column=1, value=label)
    for j, v in enumerate(values5):
        c = ws.cell(row=row, column=2 + j, value=v)
        c.number_format = fmt
    row += 1


def blank():
    global row
    row += 1


# ==================== 1. Profit & Loss Account (Rs mn) ====================
section_header(row, 'PROFIT & LOSS ACCOUNT (\u20b9 mn)')
row += 1
data_row('Gross Premium', "='P&L BS'!{c}7")
data_row('Net Premium', "='P&L BS'!{c}10")
data_row('Total Investment Income (Policyholders\u2019)', "=SUM('P&L BS'!{c}13:{c}17)")
data_row("Total Income - Policyholders' Account", "='P&L BS'!{c}28", bold=True)
data_row('Commission', "='P&L BS'!{c}31")
data_row('Operating Expenses', "='P&L BS'!{c}32")
data_row('Benefits Paid (Net)', "='P&L BS'!{c}40")
data_row("Surplus before Tax - Policyholders' Account", "='P&L BS'!{c}49")
data_row("Transfer to Shareholders' Account", "='P&L BS'!{c}55")
data_row("Total Income - Shareholders' Account", "='P&L BS'!{c}69")
data_row('Profit Before Tax (Shareholders\u2019)', "='P&L BS'!{c}81")
data_row('Profit After Tax (PAT)', "='P&L BS'!{c}84", bold=True)
blank()

# ==================== 2. Balance Sheet (Rs mn) ====================
section_header(row, 'BALANCE SHEET (\u20b9 mn)')
row += 1
data_row('Share Capital', "='P&L BS'!{c}97")
data_row('Reserves and Surplus', "='P&L BS'!{c}99")
data_row("Shareholders' Funds", "='P&L BS'!{c}101", bold=True)
data_row('Borrowings (Subordinated Debt)', "='P&L BS'!{c}104")
data_row('Policy Liabilities (Non-unit/Mathematical Reserves)', "='P&L BS'!{c}108")
data_row('Provision for Linked Liabilities', "='P&L BS'!{c}109")
data_row("Policyholders' Funds", "='P&L BS'!{c}110", bold=True)
data_row('Total Assets / Total Liabilities', "='P&L BS'!{c}117", bold=True)
data_row("Shareholders' Investments", "='P&L BS'!{c}120")
data_row("Policyholders' Investments", "='P&L BS'!{c}121")
data_row('Assets Held to Cover Linked Liabilities', "='P&L BS'!{c}122")
blank()

# ==================== 3. Growth Matrix - P&L (%, YoY) ====================
section_header(row, 'GROWTH MATRIX - P&L (%, YoY)')
row += 1
data_row('Gross Premium growth', "='P&L BS'!{c}7/'P&L BS'!{p}7-1", fmt=RATIO_FMT, needs_prev=True)
data_row('Net Premium growth', "='P&L BS'!{c}10/'P&L BS'!{p}10-1", fmt=RATIO_FMT, needs_prev=True)
data_row("Total Income growth - Policyholders' Account", "='P&L BS'!{c}28/'P&L BS'!{p}28-1", fmt=RATIO_FMT, needs_prev=True)
data_row('PAT growth', "='P&L BS'!{c}84/'P&L BS'!{p}84-1", fmt=RATIO_FMT, needs_prev=True)
blank()

# ==================== 4. Growth Matrix - Balance Sheet (%, YoY) ====================
section_header(row, 'GROWTH MATRIX - BALANCE SHEET (%, YoY)')
row += 1
data_row("Shareholders' Funds growth", "='P&L BS'!{c}101/'P&L BS'!{p}101-1", fmt=RATIO_FMT, needs_prev=True)
data_row('Policy Liabilities growth', "='P&L BS'!{c}108/'P&L BS'!{p}108-1", fmt=RATIO_FMT, needs_prev=True)
data_row("Policyholders' Funds growth", "='P&L BS'!{c}110/'P&L BS'!{p}110-1", fmt=RATIO_FMT, needs_prev=True)
data_row('Total Assets growth', "='P&L BS'!{c}117/'P&L BS'!{p}117-1", fmt=RATIO_FMT, needs_prev=True)
blank()

# ==================== 5. New Business & Embedded Value ====================
section_header(row, 'NEW BUSINESS & EMBEDDED VALUE')
row += 1
data_row('APE', "='EV Calculation'!{c}49")
data_row('Value of New Business (VNB)', "='EV Calculation'!{c}44")
data_row('VNB Margin (%)', "='EV Calculation'!{c}47", fmt=RATIO_FMT)
data_row('Embedded Value (EV)', "='EV Calculation'!{c}17", bold=True)
vif_row = row
data_row('Value of In-Force (VIF)', '=IF(\'EV Calculation\'!{c}15="","",\'EV Calculation\'!{c}15)')
ws.cell(row=vif_row, column=12, value='FY27E-FY30E blank: the FS/RC/ANW/PVFP/VIF component split is not projected, only the aggregate EV walk - see EV Calculation tab').font = GREY_ITALIC
data_row('EV Operating Profit (EVOP)', "='EV Calculation'!{c}18")
data_row('Return on Embedded Value (RoEV)', "='EV Calculation'!{c}19", fmt=RATIO_FMT)
data_row('Growth in EV (y/y)', "='EV Calculation'!{c}20", fmt=RATIO_FMT)
blank()

# ==================== 6. Yields / Costs ====================
section_header(row, 'YIELDS / COSTS')
row += 1
data_row("Investment Yield - Policyholders' (Net investment income / Avg PH+Linked investments)",
         "=SUM('P&L BS'!{c}13:{c}17)/AVERAGE('P&L BS'!{p}121+'P&L BS'!{p}122,'P&L BS'!{c}121+'P&L BS'!{c}122)",
         fmt=RATIO_FMT, needs_prev=True)
data_row('Commission Ratio (Commission / Gross Premium)', "='P&L BS'!{c}31/'P&L BS'!{c}7", fmt=RATIO_FMT)
data_row('Operating Expense Ratio (Opex / Gross Premium)', "='P&L BS'!{c}32/'P&L BS'!{c}7", fmt=RATIO_FMT)
data_row('Expense of Management Ratio ((Commn+Opex) / Gross Premium)',
         "=('P&L BS'!{c}31+'P&L BS'!{c}32)/'P&L BS'!{c}7", fmt=RATIO_FMT)
data_row('Net Retention Ratio (Net Premium / Gross Premium)', "='P&L BS'!{c}10/'P&L BS'!{c}7", fmt=RATIO_FMT)
blank()

# ==================== 7. Asset Quality / Persistency ====================
section_header(row, 'ASSET QUALITY / PERSISTENCY')
row += 1
value_row('13th month persistency', [0.857, 0.866, 0.890, 0.891, 0.845])
value_row('25th month persistency', [0.772, 0.778, 0.805, 0.826, 0.810])
value_row('37th month persistency', [0.671, 0.713, 0.723, 0.752, 0.763])
value_row('49th month persistency', [0.637, 0.642, 0.685, 0.695, 0.718])
value_row('61st month persistency', [0.544, 0.657, 0.644, 0.641, 0.616])
ws.cell(row=row, column=1, value='Conservation Ratio (blended)')
ws.cell(row=row, column=8, value='No blended figure disclosed - only per-segment; see AR Analytical Ratio note').font = GREY_ITALIC
row += 1
ws.cell(row=row, column=1, value='Gross / Net NPA Ratio (investment book)')
for j in range(5):
    ws.cell(row=row, column=2 + j, value='NIL')
row += 1
blank()

# ==================== 8. Solvency / Capital Adequacy ====================
section_header(row, 'SOLVENCY / CAPITAL ADEQUACY')
row += 1
data_row('Solvency Ratio', "=SOLVENCY!{c}6", fmt=RATIO_FMT, bold=True)
data_row('Regulatory Minimum', "=SOLVENCY!{c}7", fmt=RATIO_FMT)
data_row('Headroom over Minimum', "=SOLVENCY!{c}8", fmt=RATIO_FMT)
data_row("Policyholders' Liabilities / Shareholders' Funds", "='P&L BS'!{c}144", fmt=X_FMT)
blank()

# ==================== 9. Valuation Table ====================
section_header(row, 'VALUATION TABLE')
row += 1
data_row('Profit After Tax (PAT, \u20b9 mn)', "='P&L BS'!{c}84", bold=True)
SHARES_ROW = row
data_row('No. of Shares (mn) [Face Value \u20b910, memo]', "='P&L BS'!{c}141")
ws.cell(row=SHARES_ROW, column=1).font = GREY_ITALIC
for col in COLS:
    ws[f'{col}{SHARES_ROW}'].font = GREY_ITALIC
data_row('Basic EPS (\u20b9)', "='P&L BS'!{c}142", fmt=RS_FMT)
data_row('Dividend Per Share (\u20b9)', "='P&L BS'!{c}89/'P&L BS'!{c}141", fmt=RS_FMT)
data_row('Book Value Per Share (\u20b9)', "='P&L BS'!{c}143", fmt=RS_FMT)
EV_PER_SHARE_ROW = row
data_row('EV Per Share (\u20b9)', "='EV Calculation'!{c}17/'P&L BS'!{c}141", fmt=RS_FMT)
data_row('P/E (x) [at CMP]', "=$R$6/'P&L BS'!{c}142", fmt=X_FMT)
data_row('P/EV (x) [at CMP]', "=$R$6/('EV Calculation'!{c}17/'P&L BS'!{c}141)", fmt=X_FMT)
data_row('P/B (x) [at CMP]', "=$R$6/'P&L BS'!{c}143", fmt=X_FMT)
data_row('Dividend Yield (%) [at CMP]', "=('P&L BS'!{c}89/'P&L BS'!{c}141)/$R$6", fmt=RATIO_FMT)
blank()

# ==================== 10. Du Pont Decomposition (%, of Average Total Assets) ====================
section_header(row, 'DU PONT DECOMPOSITION (%, of Average Total Assets)')
row += 1
data_row('Net Premium / Avg. Total Assets', "='P&L BS'!{c}10/AVERAGE('P&L BS'!{p}117,'P&L BS'!{c}117)", fmt=RATIO_FMT, needs_prev=True)
data_row("Total Income (Policyholders') / Avg. Total Assets [Asset Turnover]",
         "='P&L BS'!{c}28/AVERAGE('P&L BS'!{p}117,'P&L BS'!{c}117)", fmt=RATIO_FMT, needs_prev=True)
data_row('PAT / Total Income (Policyholders\u2019) [Net Margin]', "='P&L BS'!{c}84/'P&L BS'!{c}28", fmt=RATIO_FMT)
data_row('Avg. Total Assets / Avg. Shareholders\u2019 Funds [Leverage]',
         "=AVERAGE('P&L BS'!{p}117,'P&L BS'!{c}117)/AVERAGE('P&L BS'!{p}101,'P&L BS'!{c}101)", fmt=X_FMT, needs_prev=True)
data_row('Return on Assets (PAT / Avg. Total Assets)', "='P&L BS'!{c}84/AVERAGE('P&L BS'!{p}117,'P&L BS'!{c}117)", fmt='0.00%', needs_prev=True)
data_row('Return on Equity (RoE) [= RoA x Leverage]',
         "='P&L BS'!{c}84/AVERAGE('P&L BS'!{p}101,'P&L BS'!{c}101)", fmt=RATIO_FMT, bold=True, needs_prev=True)
blank()

ws.cell(row=row, column=1,
        value='Source: Company filings - Annual Reports, Quarterly Results, IRDAI Public Disclosures (FY22A-FY26A, Q1FY26-Q1FY27). FY27E-FY30E are model estimates.').font = GREY_ITALIC

# ==================== Valuation Snapshot - SIDE PANEL, columns Q:S ====================
ws['Q4'] = 'VALUATION SNAPSHOT'
ws['Q4'].font = WHITE_BOLD
ws['Q4'].fill = HEADER_FILL
for c in range(17, 20):  # Q,R,S
    ws.cell(row=4, column=c).fill = HEADER_FILL

ws['Q6'] = 'Current Market Price (\u20b9)'
ws['R6'] = 494.90
ws['R6'].fill = INPUT_FILL
ws['R6'].font = BOLD
ws['R6'].number_format = RS_FMT
ws['S6'] = 'as of 17-Sep-2026 (NSE) - update as needed'
ws['S6'].font = GREY_ITALIC

ws['Q7'] = 'Target multiple on FY28E EV/share (x)'
ws['R7'] = 1.5
ws['R7'].fill = INPUT_FILL
ws['R7'].font = BOLD
ws['R7'].number_format = X_FMT
ws['S7'] = 'Adjustable input - re-rating/de-rating case can be tested here'
ws['S7'].font = GREY_ITALIC

ws['Q8'] = 'FY28E EV per share (\u20b9)'
ws['R8'] = f'=H{EV_PER_SHARE_ROW}'  # pulls from the Valuation Table's own EV Per Share row (single source of truth) - per user edit, keep this linkage on rebuild
ws['R8'].number_format = RS_FMT

ws['Q9'] = 'Fair Value / Target Price (\u20b9)'
ws['R9'] = '=R7*R8'
ws['R9'].font = BOLD
ws['R9'].number_format = RS_FMT

ws['Q10'] = 'Upside / (Downside) to Fair Value (%)'
ws['R10'] = '=R9/R6-1'
ws['R10'].font = BOLD
ws['R10'].number_format = RATIO_FMT

ws['Q11'] = 'View'
ws['R11'] = '=IF(R10>0.20,"BUY",IF(R10>-0.10,"HOLD","SELL"))'
ws['R11'].font = Font(bold=True, size=12)
ws['R11'].fill = RATING_FILL
ws['S11'] = 'BUY if upside >20%; HOLD -10% to +20%; SELL if downside >10% - thresholds adjustable'
ws['S11'].font = GREY_ITALIC

ws['Q13'] = 'Market Cap (\u20b9 mn)'
ws['R13'] = f'=R6*F{SHARES_ROW}'
ws['R13'].number_format = NUM_FMT

# ==================== EV Sensitivity -> Target Price (side panel, Q:T) ====================
# Target Price scales linearly with FY28E EV since the target multiple and share count are
# held fixed, so Target Price (scenario) = Base Target Price x (1 + FY28E EV impact %).
srow = 15
ws.cell(row=srow, column=17, value='EV SENSITIVITY - IMPACT ON TARGET PRICE').font = WHITE_BOLD
ws.cell(row=srow, column=17).fill = HEADER_FILL
for c in range(18, 21):  # R,S,T
    ws.cell(row=srow, column=c).fill = HEADER_FILL
srow += 1

ws.cell(row=srow, column=17, value='Scenario (stress on FY28E EV)').font = WHITE_BOLD
ws.cell(row=srow, column=18, value='EV Impact (%)').font = WHITE_BOLD
ws.cell(row=srow, column=19, value='Target Price (\u20b9)').font = WHITE_BOLD
ws.cell(row=srow, column=20, value='Upside/(Downside)').font = WHITE_BOLD
for c in range(17, 21):
    ws.cell(row=srow, column=c).fill = HEADER_FILL
    ws.cell(row=srow, column=c).font = WHITE_BOLD
srow += 1

ws.cell(row=srow, column=17, value='Base Case')
ws.cell(row=srow, column=18, value=0.0)
ws.cell(row=srow, column=18).number_format = RATIO_FMT
ws.cell(row=srow, column=19, value='=$R$9')
ws.cell(row=srow, column=19).number_format = RS_FMT
ws.cell(row=srow, column=19).font = BOLD
ws.cell(row=srow, column=20, value='=$R$10')
ws.cell(row=srow, column=20).number_format = RATIO_FMT
ws.cell(row=srow, column=17).font = BOLD
srow += 1

SENSITIVITY_SCENARIOS = [
    ('Reference rates +100 bps', 8),
    ('Reference rates -100 bps', 9),
    ('Acquisition expenses +10%', 10),
    ('Acquisition expenses -10%', 11),
    ('Maintenance expenses +10%', 12),
    ('Maintenance expenses -10%', 13),
    ('Persistency +10% (discontinuance/withdrawal)', 14),
    ('Persistency -10%', 15),
    ('Mortality/morbidity +10%', 16),
    ('Mortality/morbidity -10%', 17),
    ('Tax rate increased to 25%', 18),
    ('Equity values +10%', 19),
    ('Equity values -10%', 20),
]
for label, sens_row in SENSITIVITY_SCENARIOS:
    ws.cell(row=srow, column=17, value=label)  # Q = scenario label
    c_impact = ws.cell(row=srow, column=18, value=f"='Sensitivity Analysis'!H{sens_row}")  # R = EV impact %
    c_impact.number_format = RATIO_FMT
    c_tp = ws.cell(row=srow, column=19, value=f'=$R$9*(1+R{srow})')  # S = target price, driven by THIS row's R (impact)
    c_tp.number_format = RS_FMT
    c_up = ws.cell(row=srow, column=20, value=f'=S{srow}/$R$6-1')  # T = upside, driven by THIS row's S (target price)
    c_up.number_format = RATIO_FMT
    srow += 1

ws.cell(row=srow, column=17,
        value='Basis: FY28E EV sensitivities (EV Calculation methodology, see Sensitivity Analysis tab); Target Price moves linearly with FY28E EV at a constant 1.5x multiple.').font = GREY_ITALIC

ws.column_dimensions['A'].width = 60
for col in COLS:
    ws.column_dimensions[col].width = 12
ws.column_dimensions['Q'].width = 38
ws.column_dimensions['R'].width = 14
ws.column_dimensions['S'].width = 16
ws.column_dimensions['T'].width = 16
ws.freeze_panes = 'B5'

wb.save(PATH)
print('Saved Ratio/Summary tab. rows used:', row, '| SHARES_ROW:', SHARES_ROW)
