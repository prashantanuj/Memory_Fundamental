import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
while 'Summary' in wb.sheetnames:
    del wb['Summary']
ws = wb.create_sheet('Summary', 2)  # after P&L BS, Schedule

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
SECTION_FILL = PatternFill('solid', fgColor='D9E1F2')
BOLD = Font(bold=True)
WHITE_BOLD = Font(bold=True, color='FFFFFF')
NUM_FMT = '#,##0'
RATIO_FMT = '0.0%'
X_FMT = '0.00"x"'

YEAR_LABELS = ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A']
COLS = ['B', 'C', 'D', 'E', 'F']

ws['A2'] = "=+'P&L BS'!A2"
row = 4


def header(title):
    global row
    ws.cell(row=row, column=1, value=title)
    for j, yl in enumerate(YEAR_LABELS):
        ws.cell(row=row, column=2 + j, value=yl)
    for c in range(1, 7):
        ws.cell(row=row, column=c).font = WHITE_BOLD
        ws.cell(row=row, column=c).fill = HEADER_FILL
    row += 2


def section(title):
    global row
    ws.cell(row=row, column=1, value=title).font = BOLD
    ws.cell(row=row, column=1).fill = SECTION_FILL
    for c in range(2, 7):
        ws.cell(row=row, column=c).fill = SECTION_FILL
    row += 1


def formula_row(label, formula_template, fmt=NUM_FMT, bold=False, note=None):
    global row
    ws.cell(row=row, column=1, value=label)
    if bold:
        ws.cell(row=row, column=1).font = BOLD
    for col in COLS:
        f = formula_template.replace('{c}', col)
        c = ws.cell(row=row, column=COLS.index(col) + 2, value=f)
        c.number_format = fmt
        if bold:
            c.font = BOLD
    if note:
        ws.cell(row=row, column=8, value=note).font = Font(italic=True, size=9, color='808080')
    row += 1


def value_row(label, values, fmt=NUM_FMT, bold=False, note=None):
    global row
    ws.cell(row=row, column=1, value=label)
    if bold:
        ws.cell(row=row, column=1).font = BOLD
    for j, v in enumerate(values):
        c = ws.cell(row=row, column=2 + j, value=v)
        c.number_format = fmt
        if bold:
            c.font = BOLD
    if note:
        ws.cell(row=row, column=8, value=note).font = Font(italic=True, size=9, color='808080')
    row += 1


def placeholder_row(label, note='Pending: source not yet available'):
    global row
    ws.cell(row=row, column=1, value=label)
    ws.cell(row=row, column=8, value=note).font = Font(italic=True, size=9, color='FF0000')
    row += 1


header('Summary of Financial Statements (\u20b9 mn)')
section("Policyholders' Account")
formula_row('Gross premium income', "='P&L BS'!{c}7")
formula_row('Net premium income', "='P&L BS'!{c}10")
formula_row('Income from investments (Net)', "=SUM('P&L BS'!{c}13:{c}17)")
formula_row('Other income', "=SUM('P&L BS'!{c}20:{c}22)+SUM('P&L BS'!{c}25:{c}26)")
formula_row('Total income', "='P&L BS'!{c}28", bold=True)
formula_row('Commission', "='P&L BS'!{c}31")
formula_row('Operating expenses', "='P&L BS'!{c}32")
formula_row('Total expenses', "='P&L BS'!{c}37", bold=True)
formula_row('Benefits paid (net)', "='P&L BS'!{c}40")
formula_row('Surplus/(deficit) before tax', "='P&L BS'!{c}49")
formula_row('Surplus/(deficit) after tax', "='P&L BS'!{c}52", bold=True)
row += 1

section("Shareholders' Account")
formula_row('Total income', "='P&L BS'!{c}69")
formula_row('Total expenses', "='P&L BS'!{c}79")
formula_row('Profit/(loss) before tax', "='P&L BS'!{c}81")
formula_row('Profit/(loss) after tax', "='P&L BS'!{c}84", bold=True)
row += 2

header('Key Ratios')
section('Premium & Cost Ratios')
formula_row('Net retention ratio (Net premium / Gross premium)', "='P&L BS'!{c}10/'P&L BS'!{c}7", fmt=RATIO_FMT)
formula_row('Commission ratio (Commission / Gross premium)', "='P&L BS'!{c}31/'P&L BS'!{c}7", fmt=RATIO_FMT)
formula_row('Ratio of expenses of management ((Commission+Opex) / Gross premium)',
            "=('P&L BS'!{c}31+'P&L BS'!{c}32)/'P&L BS'!{c}7", fmt=RATIO_FMT)
formula_row('GST as % of Gross Premium', "='P&L BS'!{c}36/'P&L BS'!{c}7", fmt=RATIO_FMT)
row += 1

section('Investment Yield (simple average of opening+closing PH investments)')
formula_row("Yield on Policyholders' investments (Net)",
            "=SUM('P&L BS'!{c}13:{c}17)/AVERAGE('P&L BS'!{prev}121:{prev}122,'P&L BS'!{c}121:{c}122)",
            fmt=RATIO_FMT, note='Approx: uses average of Policyholders + Linked assets')
row += 1

section('Solvency, Leverage & Per-Share')
formula_row('Solvency Ratio (Actual)', "=SOLVENCY!{c}6", fmt=RATIO_FMT)
formula_row("Ratio of policyholders' liabilities to shareholders' funds", "='P&L BS'!{c}144", fmt=X_FMT)
formula_row('Basic Earnings Per Share (\u20b9)', "='P&L BS'!{c}142", fmt='0.00')
formula_row('Book Value Per Share (\u20b9)', "='P&L BS'!{c}143", fmt='0.00')
formula_row('Return on Equity (PAT / Avg Net Worth)',
            "='P&L BS'!{c}84/AVERAGE('P&L BS'!{prev}101,'P&L BS'!{c}101)", fmt=RATIO_FMT)
row += 2

header('New Business, Embedded Value & Persistency (from EV Calculation tab / Annual Reports)')
formula_row('Annualised Premium Equivalent (APE)', "='EV Calculation'!{c}49")
formula_row('Value of New Business (VNB)', "='EV Calculation'!{c}44")
formula_row('VNB Margin', "='EV Calculation'!{c}47", fmt=RATIO_FMT)
formula_row('Embedded Value (EV)', "='EV Calculation'!{c}17")
formula_row('EV Operating Earnings (EVOP)', "='EV Calculation'!{c}18")
formula_row('Return on Embedded Value (RoEV)', "='EV Calculation'!{c}19", fmt=RATIO_FMT)
row += 1
section('Persistency Ratio (statutory schedule, premium basis, 11-month/AR own-year figure)')
value_row('13th month persistency', [0.857, 0.866, 0.890, 0.891, 0.845], fmt=RATIO_FMT)
value_row('25th month persistency', [0.772, 0.778, 0.805, 0.826, 0.810], fmt=RATIO_FMT)
value_row('37th month persistency', [0.671, 0.713, 0.723, 0.752, 0.763], fmt=RATIO_FMT)
value_row('49th month persistency', [0.637, 0.642, 0.685, 0.695, 0.718], fmt=RATIO_FMT)
value_row('61st month persistency', [0.544, 0.657, 0.644, 0.641, 0.616], fmt=RATIO_FMT)
row += 1
placeholder_row('Conservation ratio (blended)', 'No blended figure disclosed in AR or Quarterly Results - only per-segment (13 segments); see AR Sch. 3.45/Analytical Ratio note if needed')

# Fix formula_row templates that reference {prev} - need per-column previous-col mapping
ws2 = ws
for r in range(1, ws.max_row + 1):
    for c in range(2, 7):
        cell = ws.cell(row=r, column=c)
        if isinstance(cell.value, str) and '{prev}' in cell.value:
            prev_col = get_column_letter(c - 1)
            cell.value = cell.value.replace('{prev}', prev_col)

# FY22A has no prior column in this workbook -> blank those out (no FY21 data)
for r in range(1, ws.max_row + 1):
    cell = ws.cell(row=r, column=2)
    if isinstance(cell.value, str) and '\'P&L BS\'!A' in cell.value:
        cell.value = None

ws.column_dimensions['A'].width = 58
for j in range(5):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14
ws.column_dimensions['H'].width = 40
ws.freeze_panes = 'B5'

wb.save(PATH)
print('Saved Summary tab. rows used:', row)
