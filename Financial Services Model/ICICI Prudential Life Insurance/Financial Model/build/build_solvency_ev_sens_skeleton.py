import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
BOLD = Font(bold=True)
WHITE_BOLD = Font(bold=True, color='FFFFFF')
RED_ITALIC = Font(italic=True, size=9, color='FF0000')
YEAR_LABELS = ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A']


def new_sheet(name, idx):
    while name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name, idx)
    ws['A2'] = "=+'P&L BS'!A2"
    ws.cell(row=4, column=1, value=name)
    for j, yl in enumerate(YEAR_LABELS):
        ws.cell(row=4, column=2 + j, value=yl)
    for c in range(1, 7):
        ws.cell(row=4, column=c).font = WHITE_BOLD
        ws.cell(row=4, column=c).fill = HEADER_FILL
    return ws


def placeholder(ws, row, label):
    ws.cell(row=row, column=1, value=label)
    ws.cell(row=row, column=8, value='PENDING: source from Annual Report EV/Solvency section').font = RED_ITALIC


# ================= SOLVENCY =================
ws = new_sheet('SOLVENCY', 6)
rows = [
    "Available Assets in Policyholders' Funds",
    "Liabilities (Policyholders' reserves)",
    "Other Liabilities (Policyholders' Fund)",
    "Excess in Policyholders' Funds",
    "Available Assets in Shareholders' Funds",
    "Other Liabilities (Shareholders' Fund)",
    "Excess in Shareholders' Funds",
    "Total Available Solvency Margin [ASM]",
    "Total Required Solvency Margin [RSM]",
    "Solvency Ratio (Total ASM/Total RSM)",
]
r = 6
for lbl in rows:
    placeholder(ws, r, lbl)
    r += 1
ws.column_dimensions['A'].width = 45
for j in range(5):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14
ws.column_dimensions['H'].width = 45

# ================= EV Calculation =================
ws = new_sheet('EV Calculation', 4)
r = 6
placeholder(ws, r, 'Free surplus'); r += 1
placeholder(ws, r, 'Required capital'); r += 1
placeholder(ws, r, 'Adjusted Net Worth (ANW)'); r += 2
placeholder(ws, r, 'Present Value of Future Profits (PVFP)'); r += 1
placeholder(ws, r, 'Time Value of Financial Options & Guarantees (TVFOG)'); r += 1
placeholder(ws, r, 'Cost of Residual Non-Hedgeable Risks (CRNHR)'); r += 1
placeholder(ws, r, 'Frictional Costs of Required Capital (FC)'); r += 1
placeholder(ws, r, 'Value of In-Force Business (VIF)'); r += 2
placeholder(ws, r, 'Embedded Value (EV)'); r += 1
placeholder(ws, r, 'EV Operating Earnings (EVOP)'); r += 1
placeholder(ws, r, 'Return on Embedded Value (RoEV)'); r += 2
placeholder(ws, r, 'Opening EV'); r += 1
placeholder(ws, r, 'Expected return on existing business (unwind)'); r += 1
placeholder(ws, r, 'Operating assumption changes'); r += 1
placeholder(ws, r, 'VNB added during the period'); r += 1
placeholder(ws, r, 'Operating experience variance'); r += 1
placeholder(ws, r, 'EV Operating Earnings (EVOP)'); r += 1
placeholder(ws, r, 'Economic assumption changes & investment variance'); r += 1
placeholder(ws, r, 'EV Total Earnings'); r += 1
placeholder(ws, r, 'Capital contributions / (dividends paid out)'); r += 1
placeholder(ws, r, 'Closing EV'); r += 2
placeholder(ws, r, 'Value of New Business (VNB)'); r += 1
placeholder(ws, r, 'Annualised Premium Equivalent (APE)'); r += 1
placeholder(ws, r, 'New Business Margin (VNB/APE)'); r += 1
ws.column_dimensions['A'].width = 52
for j in range(5):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14
ws.column_dimensions['H'].width = 45

# ================= Sensitivity Analysis =================
ws = new_sheet('Sensitivity Analysis', 5)
r = 6
ws.cell(row=r, column=1, value='Change in Embedded Value (%)').font = BOLD
r += 1
for lbl in ["Interest rate +100 bps", "Interest rate -100 bps", "10% increase in acquisition expenses",
            "10% decrease in acquisition expenses", "10% increase in maintenance expenses",
            "10% decrease in maintenance expenses", "10% increase in discontinuance/persistency rates",
            "10% decrease in discontinuance/persistency rates", "10% increase in mortality/morbidity rates",
            "10% decrease in mortality/morbidity rates", "Tax rate increase"]:
    placeholder(ws, r, lbl)
    r += 1
r += 1
ws.cell(row=r, column=1, value='Change in Value of New Business (%)').font = BOLD
r += 1
for lbl in ["Interest rate +100 bps", "Interest rate -100 bps", "10% increase in acquisition expenses",
            "10% decrease in acquisition expenses", "10% increase in maintenance expenses",
            "10% decrease in maintenance expenses", "10% increase in discontinuance/persistency rates",
            "10% decrease in discontinuance/persistency rates", "10% increase in mortality/morbidity rates",
            "10% decrease in mortality/morbidity rates", "Tax rate increase"]:
    placeholder(ws, r, lbl)
    r += 1
ws.column_dimensions['A'].width = 52
for j in range(5):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14
ws.column_dimensions['H'].width = 45

# ================= Quarterly (skeleton only, filled later) =================
ws = new_sheet('Quarterly', 1)
q_labels = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
ws.cell(row=4, column=1, value='Quarterly (\u20b9 mn)')
for j, ql in enumerate(q_labels):
    ws.cell(row=4, column=2 + j, value=ql)
    ws.cell(row=4, column=2 + j).font = WHITE_BOLD
    ws.cell(row=4, column=2 + j).fill = HEADER_FILL
placeholder(ws, 6, "POLICYHOLDERS' A/C - pending Quarterly Result extraction")
placeholder(ws, 7, "SHAREHOLDERS' A/C - pending")
placeholder(ws, 8, "Balance Sheet - pending")
placeholder(ws, 9, "Key Ratios - pending")
ws.column_dimensions['A'].width = 45

wb.save(PATH)
print('Saved skeletons. Sheets now:', wb.sheetnames)
