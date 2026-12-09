# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
while 'SOLVENCY' in wb.sheetnames:
    del wb['SOLVENCY']
ws = wb.create_sheet('SOLVENCY', 6)

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
BOLD = Font(bold=True)
WHITE_BOLD = Font(bold=True, color='FFFFFF')
RED_ITALIC = Font(italic=True, size=9, color='FF0000')
NUM_FMT = '#,##0'
RATIO_FMT = '0.0%'

YEAR_LABELS = ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A']
COLS = ['B', 'C', 'D', 'E', 'F']

ws['A2'] = "=+'P&L BS'!A2"
ws.cell(row=4, column=1, value='SOLVENCY')
for j, yl in enumerate(YEAR_LABELS):
    ws.cell(row=4, column=2 + j, value=yl)
for c in range(1, 7):
    ws.cell(row=4, column=c).font = WHITE_BOLD
    ws.cell(row=4, column=c).fill = HEADER_FILL

row = 6
ws.cell(row=row, column=1, value='Actual Solvency Ratio').font = BOLD
actual = [2.045, 2.089, 1.918, 2.122, 2.273]
for j, v in enumerate(actual):
    c = ws.cell(row=row, column=2 + j, value=v)
    c.number_format = RATIO_FMT
    c.font = BOLD
row += 1

ws.cell(row=row, column=1, value='Regulatory Minimum (Required Solvency Ratio)')
for j in range(5):
    c = ws.cell(row=row, column=2 + j, value=1.50)
    c.number_format = RATIO_FMT
row += 1

ws.cell(row=row, column=1, value='Solvency Headroom (Actual - Minimum)')
for j, col in enumerate(COLS):
    c = ws.cell(row=row, column=2 + j, value=f'={col}6-{col}7')
    c.number_format = RATIO_FMT
row += 2

ws.cell(row=row, column=1, value="Available Solvency Margin (ASM), \u20b9 mn")
ws.cell(row=row, column=8, value='Not disclosed in Annual Reports or Quarterly Public Disclosures - only the aggregate ratio is published. Absolute ASM/RSM and the Policyholders/Shareholders excess split require IRDAI Form KT/NL, a separate filing not provided.').font = RED_ITALIC
row += 1
ws.cell(row=row, column=1, value="  of which: Excess in Policyholders' Funds")
row += 1
ws.cell(row=row, column=1, value="  of which: Excess in Shareholders' Funds")
row += 1
ws.cell(row=row, column=1, value='Required Solvency Margin (RSM), \u20b9 mn')
row += 2

ws.cell(row=row, column=1, value='Memo: Debt-Equity Ratio (SEBI LODR, from FY2025)').font = Font(italic=True)
debt_equity = [None, None, None, 0.22, 0.19]
for j, v in enumerate(debt_equity):
    if v is not None:
        c = ws.cell(row=row, column=2 + j, value=v)
        c.number_format = '0.00'
row += 1
ws.cell(row=row, column=1, value='Memo: Debt Service Coverage Ratio (from FY2025)').font = Font(italic=True)
dscr = [None, None, None, 12.74, 10.36]
for j, v in enumerate(dscr):
    if v is not None:
        c = ws.cell(row=row, column=2 + j, value=v)
        c.number_format = '0.00"x"'
row += 1

ws.cell(row=row + 1, column=1, value='Source: Annual Reports (Management Report / MD&A / statutory Analytical Ratio schedule), FY2022-FY2026').font = Font(italic=True, size=9)

ws.column_dimensions['A'].width = 52
for j in range(5):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14
ws.column_dimensions['H'].width = 55

wb.save(PATH)
print('Saved SOLVENCY tab.')
