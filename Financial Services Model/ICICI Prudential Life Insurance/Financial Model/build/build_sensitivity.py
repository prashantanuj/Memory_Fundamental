# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
while 'Sensitivity Analysis' in wb.sheetnames:
    del wb['Sensitivity Analysis']
ws = wb.create_sheet('Sensitivity Analysis', 5)

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
BOLD = Font(bold=True)
WHITE_BOLD = Font(bold=True, color='FFFFFF')
RED_ITALIC = Font(italic=True, size=9, color='FF0000')
PCT_FMT = '0.0%'

YEAR_LABELS = ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A']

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


def data_row(label, values, fmt=PCT_FMT, bold=False, note=None):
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
        ws.cell(row=row, column=8, value=note).font = RED_ITALIC
    row += 1


header('Change in Embedded Value (%) under stress scenarios')
data_row('Base results (EV, \u20b9 bn - memo)', [316.25, 356.34, 423.37, 479.51, 529.89], fmt='#,##0.00')
row += 1
data_row('Reference rates +100 bps', [-0.042, -0.035, -0.035, -0.035, -0.018])
data_row('Reference rates -100 bps', [0.046, 0.037, 0.038, 0.038, 0.016])
data_row('Acquisition expenses +10%', [-0.007, 0.000, 0.000, 0.000, 0.000])
data_row('Acquisition expenses -10%', [0.007, 0.000, 0.000, 0.000, 0.000])
data_row('Maintenance expenses +10%', [-0.019, -0.008, -0.008, -0.007, -0.006])
data_row('Maintenance expenses -10%', [0.019, 0.008, 0.008, 0.007, 0.006])
data_row('Persistency +10% (discontinuance/partial withdrawal)', [-0.010, -0.005, -0.004, -0.004, -0.006])
data_row('Persistency -10%', [0.010, 0.006, 0.004, 0.004, 0.007])
data_row('Mortality/morbidity +10%', [-0.019, -0.019, -0.020, -0.024, -0.026])
data_row('Mortality/morbidity -10%', [0.019, 0.020, 0.021, 0.023, 0.026])
data_row('Tax rate increased to 25%', [-0.063, -0.064, -0.066, -0.065, -0.066])
data_row('Equity values +10%', [0.019, 0.017, 0.016, 0.014, 0.015])
data_row('Equity values -10%', [-0.019, -0.017, -0.017, -0.015, -0.015])
row += 2

header('Change in Value of New Business (VNB) - FY22-FY24 (%); Change in VNB Margin (pp) - FY25-FY26')
ws.cell(row=row - 2, column=8, value='IMPORTANT: metric changed from FY2025. FY22-FY24 = % change in VNB (rupee value). FY25-FY26 = change in VNB margin (percentage points of VNB/APE). NOT directly comparable across the two eras - see note.').font = RED_ITALIC
data_row('Base results (VNB \u20b9bn FY22-24 / VNB margin % FY25-26 - memo)', [21.63, 27.65, 22.27, 0.228, 0.247], fmt='#,##0.00')
row += 1
data_row('Reference rates +100 bps', [-0.035, -0.042, -0.117, -0.037, -0.014])
data_row('Reference rates -100 bps', [0.032, 0.048, 0.109, 0.039, 0.006])
data_row('Acquisition expenses +10%', [-0.023, -0.118, -0.180, -0.039, -0.047])
data_row('Acquisition expenses -10%', [0.023, 0.118, 0.181, 0.039, 0.048])
data_row('Maintenance expenses +10%', [-0.083, -0.023, -0.034, -0.008, -0.007])
data_row('Maintenance expenses -10%', [0.084, 0.023, 0.034, 0.008, 0.007])
data_row('Persistency +10% (discontinuance/partial withdrawal)', [-0.049, -0.034, -0.048, -0.016, -0.019])
data_row('Persistency -10%', [0.053, 0.036, 0.051, 0.018, 0.021])
data_row('Mortality/morbidity +10%', [-0.083, -0.100, -0.149, -0.036, -0.046],
         note='AR2022 print appears to duplicate the maintenance-expense row here (table-extraction artifact) - verify against AR2022 p.610 before relying on this cell for FY2022.')
data_row('Mortality/morbidity -10%', [0.084, 0.101, 0.150, 0.036, 0.046])
data_row('Tax rate increased to 25%', [-0.103, -0.104, -0.114, -0.024, -0.025])
data_row('Equity values +10%', [0.006, 0.004, 0.011, 0.003, 0.003])
data_row('Equity values -10%', [-0.006, -0.004, -0.010, -0.003, -0.003])
row += 2

ws.cell(row=row, column=1, value='Source: Annual Reports, EV Results - Sensitivity Analysis section, FY2022-FY2026').font = Font(italic=True, size=9)

ws.column_dimensions['A'].width = 58
for j in range(5):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14
ws.column_dimensions['H'].width = 70

wb.save(PATH)
print('Saved Sensitivity Analysis tab. rows used:', row)
