import sys, os, json
sys.path.insert(0, os.path.dirname(__file__))
from common import CONSOL, YEARS, YEAR_LABELS, get_block, find_row, LAKH_TO_MN, BASE
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PD_PARSED = os.path.join(BASE, 'Public Disclosures', 'parsed')
BS_DATA = {}
for fy in YEARS:
    with open(os.path.join(PD_PARSED, fy + '_BS.json'), encoding='utf-8') as f:
        BS_DATA[fy] = json.load(f)

wb = openpyxl.load_workbook(r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx')
while 'P&L BS' in wb.sheetnames:
    del wb['P&L BS']
ws = wb.create_sheet('P&L BS', 0)  # make it first sheet

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
SECTION_FILL = PatternFill('solid', fgColor='D9E1F2')
BOLD = Font(bold=True)
WHITE_BOLD = Font(bold=True, color='FFFFFF')
NUM_FMT = '#,##0'

ws['A2'] = 'ICICI Prudential Life Insurance'
ws['A2'].font = Font(bold=True, size=14)

row = 4


def header(title):
    global row
    ws.cell(row=row, column=1, value=title)
    for j, yl in enumerate(YEAR_LABELS):
        ws.cell(row=row, column=2 + j, value=yl)
    for c in range(1, 2 + len(YEAR_LABELS)):
        ws.cell(row=row, column=c).font = WHITE_BOLD
        ws.cell(row=row, column=c).fill = HEADER_FILL
    row += 2


def section(title):
    global row
    ws.cell(row=row, column=1, value=title).font = BOLD
    ws.cell(row=row, column=1).fill = SECTION_FILL
    for c in range(2, 2 + len(YEAR_LABELS)):
        ws.cell(row=row, column=c).fill = SECTION_FILL
    row += 1


def data_row(label, values, bold=False, indent=0, fmt=NUM_FMT):
    global row
    ws.cell(row=row, column=1, value=('    ' * indent) + label)
    if bold:
        ws.cell(row=row, column=1).font = BOLD
    for j, v in enumerate(values):
        c = ws.cell(row=row, column=2 + j, value=v)
        c.number_format = fmt
        if bold:
            c.font = BOLD
    row += 1


def ra_row(*substrings, scale=LAKH_TO_MN):
    vals = []
    for fy in YEARS:
        rows = get_block(fy, 'RA')
        v = find_row(rows, *substrings)
        vals.append(v[17] * scale if v is not None else None)  # index 17 = Grand Total
    return vals


def pl_row_current_year(*substrings, scale=LAKH_TO_MN):
    vals = []
    for fy in YEARS:
        rows = get_block(fy, 'PL')
        v = find_row(rows, *substrings)
        vals.append(v[1] * scale if v is not None and len(v) >= 2 else None)  # index1 = current FY (year ended)
    return vals


def bs_row(*substrings, scale=LAKH_TO_MN, prior=False, exact=False):
    vals = []
    for fy in YEARS:
        d = BS_DATA[fy]
        v = None
        if exact:
            for k, vv in d.items():
                if k.strip().lower() == substrings[0].lower():
                    v = vv
                    break
        else:
            for k, vv in d.items():
                if all(s.lower() in k.lower() for s in substrings):
                    v = vv
                    break
        idx = 1 if prior else 0
        vals.append(v[idx] * scale if v is not None and len(v) > idx else None)
    return vals


header("Revenue Account (Policyholders' Account, \u20b9 mn)")
section('Premiums earned - net')
data_row('(a) Premium', ra_row('(a) premium l-4'))
data_row('(b) Reinsurance ceded', ra_row('reinsurance ceded'))
data_row('(c) Reinsurance accepted', ra_row('reinsurance accepted'))
premium_subtotal_row = row
data_row('Sub-Total (Net Premium)', [None] * 5, bold=True)
for j, col in enumerate(['B', 'C', 'D', 'E', 'F']):
    c = ws.cell(row=premium_subtotal_row, column=2 + j, value=f'=SUM({col}{premium_subtotal_row-3}:{col}{premium_subtotal_row-1})')
    c.number_format = NUM_FMT
    c.font = BOLD
row += 1

section('Income from Investments (Net)')
data_row('(a) Interest, Dividends & Rent - Gross', ra_row('interest, dividends'))
data_row('(b) Profit on sale/redemption of investments', ra_row('profit on sale'))
data_row('(c) (Loss on sale/redemption of investments)', ra_row('loss on sale'))
data_row('(d) Transfer/Gain on revaluation/change in fair value', ra_row('transfer/gain on revaluation'))
data_row('(e) (Amortisation of Premium)/Discount on investments', ra_row('amortisation of premium'))
row += 1

section('Other Income')
data_row('(a) Income on unclaimed amount of policyholders', ra_row('income on unclaimed amount'))
data_row('(b) Fees and charges', ra_row('fees and charges'))
data_row('(c) Miscellaneous income', ra_row('miscellaneous income'))
row += 1

section("Contribution from Shareholders' A/c")
data_row('(a) Towards Excess Expenses of Management', ra_row('towards excess expenses'))
data_row('(b) Towards deficit funding and others', ra_row('towards deficit funding'))
row += 1

data_row('Total Income (A)', ra_row('total (a)'), bold=True)
row += 1

section('Expenses')
data_row('Commission', ra_row('commission l-5'))
data_row('Operating Expenses related to Insurance Business', ra_row('operating expenses related to insurance business'))
data_row('Provision for doubtful debts', ra_row('provision for doubtful debts'))
data_row('Bad debts written off', ra_row('bad debts written off'))
data_row('Provision for diminution in value of investments (Net)', ra_row('for diminution in the value'))
data_row('Goods and Services Tax on ULIP Charges', ra_row('goods and services tax on ulip'))
data_row('Total Expenses (B)', ra_row('total (b)'), bold=True)
row += 1

section('Benefits Paid & Change in Liability')
data_row('Benefits Paid (Net)', ra_row('benefits paid (net) l-7'))
data_row('Interim Bonuses Paid', ra_row('interim bonuses paid'))
data_row('(a) Gross change in policy liabilities (mathematical reserves)', ra_row('(a) gross**'))
data_row('(b) Amount ceded in Reinsurance', ra_row('amount ceded in reinsurance'))
data_row('(c) Amount accepted in Reinsurance', ra_row('amount accepted in reinsurance'))
data_row('(d) Fund Reserve for Linked Policies', ra_row('fund reserve for linked policies'))
data_row('(e) Fund for Discontinued Policies', ra_row('fund for discontinued policies'))
data_row('Total (C)', ra_row('total (c)'), bold=True)
row += 1

data_row('Surplus/(Deficit) before Tax (A-B-C)', ra_row('surplus/(deficit) (d)'), bold=True)
data_row('  (a) Current tax credit/(charge)', ra_row('current tax credit'))
data_row('  (b) Deferred tax credit/(charge)', ra_row('deferred tax credit'))
data_row('Surplus/(Deficit) after Tax', ra_row('surplus/(deficit) after tax'), bold=True)
row += 1

section('Appropriations')
data_row("1. Transfer to Shareholders' Account", ra_row('transfer to shareholders'))
data_row('2. Transfer to Other Reserves', ra_row('transfer to other reserves'))
data_row('3. Balance being Funds for Future Appropriations', ra_row('balance being funds for future'))
row += 2

# ================= Shareholders P&L =================
header("Profit and Loss Account (Shareholders' Account, \u20b9 mn)")
data_row("Amounts transferred from Policyholders' Account", pl_row_current_year('amounts transferred from the policyholders'))
section('Income from Investments')
data_row('(a) Interest, Dividends & Rent - Gross', pl_row_current_year('interest, dividends'))
data_row('(b) Profit on sale/redemption of investments', pl_row_current_year('profit on sale'))
data_row('(c) (Loss on sale/redemption of investments)', pl_row_current_year('loss on sale'))
data_row('(d) Amortisation of Premium/Discount on Investments (Net)', pl_row_current_year('amortisation of premium'))
data_row('Other Income', pl_row_current_year('other income'))
data_row('Total Income (A)', pl_row_current_year('total (a)'), bold=True)
row += 1
section('Expenses')
data_row('Expenses other than those directly related to insurance business', pl_row_current_year('expense other than those directly related'))
data_row('Managerial Remuneration', pl_row_current_year('managerial remuneration'))
data_row('Interest on subordinated debt', pl_row_current_year('interest on subordinated debt'))
data_row('Expenses towards CSR activities', pl_row_current_year('expenses towards csr'))
data_row("Amount Transferred to Policyholders' Account", pl_row_current_year("amount transferred to policyholders"))
data_row('Provision for diminution in value of investments (Net)', pl_row_current_year('for diminution in the value'))
data_row('Provision for doubtful debts', pl_row_current_year('provision for doubtful debts'))
data_row('Total Expenses (B)', pl_row_current_year('total (b)'), bold=True)
row += 1
data_row('Profit/(Loss) before Tax', pl_row_current_year('profit/ (loss) before tax'), bold=True)
data_row('  (a) Current tax credit/(charge)', pl_row_current_year('current tax credit'))
data_row('  (b) Deferred tax credit/(charge)', pl_row_current_year('deferred tax credit'))
data_row('Profit/(Loss) after Tax', pl_row_current_year('profit / (loss) after tax'), bold=True)
row += 1
section('Appropriations')
data_row('(a) Balance at the beginning of the period', pl_row_current_year('balance at the beginning'))
data_row('(b) Interim dividend paid', pl_row_current_year('interim dividend paid'))
data_row('(c) Final dividend paid', pl_row_current_year('final dividend paid'))
data_row('(d) Transfer to reserves/other accounts', pl_row_current_year('transfer to reserves'))
data_row('Profit/Loss carried forward to Balance Sheet', pl_row_current_year('profit/loss carried forward'), bold=True)
row += 2

# ================= Balance Sheet =================
header('Balance Sheet (\u20b9 mn)')
section("Shareholders' Funds")
data_row('Share Capital', bs_row('share capital'))
data_row('Share Application Money Pending Allotment', bs_row('share application money'))
data_row('Reserves and Surplus', bs_row('reserves and surplus'))
fvca_sh = bs_row('credit/[debit] fair value change account')
data_row('Credit/(Debit) Fair Value Change Account (Shareholders)', fvca_sh)
data_row("Shareholders' Funds - Sub-Total", bs_row('Sub-Total', exact=True), bold=True)
row += 1
section('Borrowings')
data_row('Borrowings (Subordinated Debt)', bs_row('borrowings'))
row += 1
section("Policyholders' Funds")
data_row('Credit/(Debit) Fair Value Change Account (incl. Revaluation Reserve)', bs_row('fair value change account*'))
data_row('Policy Liabilities (Non-unit/Mathematical Reserves)', bs_row('policy liabilities'))
data_row('Provision for Linked Liabilities', bs_row('provision for linked liabilities'))
data_row("Policyholders' Funds - Sub-Total", bs_row('Sub-Total (2)', exact=True), bold=True)
row += 1
section('Funds for Future Appropriations')
data_row('Linked', bs_row('Linked', exact=True))
data_row('Non-Linked (Non-Par)', bs_row('non-linked (non-par)'))
data_row('Non-Linked (Par)', bs_row('non-linked (par)'))
data_row('Deferred Tax Liabilities (Net)', bs_row('deferred tax liabilities'))
data_row('Total (Sources of Funds)', bs_row('Total', exact=True), bold=True)
row += 1

section('Application of Funds - Investments')
data_row("Shareholders'", bs_row('shareholders'))
data_row("Policyholders'", bs_row('policyholders'))
data_row('Assets Held to Cover Linked Liabilities', bs_row('assets held to cover linked'))
data_row('Loans', bs_row('loans'))
data_row('Fixed Assets - Net Block', bs_row('fixed assets'))
data_row('Deferred Tax Assets (Net)', bs_row('deferred tax assets'))
row += 1
section('Net Current Assets')
data_row('Cash and Bank Balances', bs_row('cash and bank balances'))
data_row('Advances and Other Assets', bs_row('advances and other assets'))
data_row('Current Assets Sub-Total (A)', bs_row('sub-total (a)'))
data_row('Current Liabilities', bs_row('current liabilities'))
data_row('Provisions', bs_row('provisions', 'l-20'))
data_row('Current Liabilities & Provisions Sub-Total (B)', bs_row('sub-total (b)'))
data_row('Net Current Assets (A-B)', bs_row('net current assets'), bold=True)
row += 1
data_row('Miscellaneous Expenditure (not written off)', bs_row('miscellaneous expenditure'))
data_row("Debit Balance in P&L Account (Shareholders')", bs_row('debit balance in profit'))
data_row('Total Assets (Application of Funds)', bs_row('Total (2)', exact=True), bold=True)
row += 1

ws.column_dimensions['A'].width = 52
for j in range(len(YEAR_LABELS)):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14
ws.freeze_panes = 'B5'

out_path = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb.save(out_path)
print('Saved. P&L BS rows used:', row)
