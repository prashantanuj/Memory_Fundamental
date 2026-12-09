import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
ws = wb['P&L BS']

BOLD = Font(bold=True)
NUM_FMT = '#,##0'
RATIO_FMT = '0.00'

row = 139
ws.cell(row=row, column=1, value='Check (Total Sources - Total Application)').font = BOLD
for j, col in enumerate(['B', 'C', 'D', 'E', 'F']):
    ws.cell(row=row, column=2 + j, value=f'={col}117-{col}138')
    ws.cell(row=row, column=2 + j).number_format = NUM_FMT
row += 2

ws.cell(row=row, column=1, value='No. of Shares (mn) [Face Value \u20b910]').font = Font(italic=True)
share_row = row
for j, col in enumerate(['B', 'C', 'D', 'E', 'F']):
    ws.cell(row=row, column=2 + j, value=f'={col}97/10')
    ws.cell(row=row, column=2 + j).number_format = NUM_FMT
row += 1

ws.cell(row=row, column=1, value='Earnings Per Share - Basic (\u20b9)')
eps_row = row
for j, col in enumerate(['B', 'C', 'D', 'E', 'F']):
    ws.cell(row=row, column=2 + j, value=f'={col}84/{col}{share_row}')
    ws.cell(row=row, column=2 + j).number_format = RATIO_FMT
row += 1

ws.cell(row=row, column=1, value='Book Value Per Share (\u20b9)')
for j, col in enumerate(['B', 'C', 'D', 'E', 'F']):
    ws.cell(row=row, column=2 + j, value=f'={col}101/{col}{share_row}')
    ws.cell(row=row, column=2 + j).number_format = RATIO_FMT
row += 1

ws.cell(row=row, column=1, value="Ratio of Policyholders' Liabilities to Shareholders' Funds")
for j, col in enumerate(['B', 'C', 'D', 'E', 'F']):
    ws.cell(row=row, column=2 + j, value=f'={col}110/{col}101')
    ws.cell(row=row, column=2 + j).number_format = RATIO_FMT
row += 1

wb.save(PATH)
print('Saved extras. New max row:', row)
