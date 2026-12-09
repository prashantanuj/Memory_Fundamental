# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
while 'EV Calculation' in wb.sheetnames:
    del wb['EV Calculation']
ws = wb.create_sheet('EV Calculation', 4)

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
SECTION_FILL = PatternFill('solid', fgColor='D9E1F2')
BOLD = Font(bold=True)
WHITE_BOLD = Font(bold=True, color='FFFFFF')
RED_ITALIC = Font(italic=True, size=9, color='FF0000')
NUM_FMT = '#,##0'
RATIO_FMT = '0.0%'

YEAR_LABELS = ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A']
BN2M = 1000.0  # Rs billion -> Rs mn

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


def data_row(label, values, scale=BN2M, bold=False, fmt=NUM_FMT, note=None):
    global row
    ws.cell(row=row, column=1, value=label)
    if bold:
        ws.cell(row=row, column=1).font = BOLD
    for j, v in enumerate(values):
        val = None if v is None else v * scale
        c = ws.cell(row=row, column=2 + j, value=val)
        c.number_format = fmt
        if bold:
            c.font = BOLD
    if note:
        ws.cell(row=row, column=8, value=note).font = RED_ITALIC
    row += 1


header('Embedded Value Results (\u20b9 mn) - Indian Embedded Value (IEV) basis, reviewed by Milliman Advisors LLP (APS10)')
section('Components of EV')
data_row('Free surplus (FS)', [28.70, 30.47, 41.62, 74.49, 62.26])
data_row('Required capital (RC)', [54.90, 57.35, 74.19, 69.35, 70.99])
data_row('Adjusted Net Worth (ANW) = FS + RC', [83.60, 87.82, 115.80, 143.85, 133.25], bold=True)
row += 1
data_row('Present Value of Future Profits (PVFP)', [241.41, 277.44, 316.68, 345.75, 408.97])
data_row('Time Value of Financial Options & Guarantees (TVFOG)', [-0.55, -0.44, -0.04, -0.04, -0.07])
data_row('Cost of Residual Non-Hedgeable Risks (CRNHR)', [-5.07, -4.72, -4.67, -5.21, -6.81])
data_row('Frictional Cost of Required Capital (FC)', [-3.13, -3.75, -4.40, -4.83, -5.45])
data_row('Value of In-Force Business (VIF)', [232.66, 268.52, 307.56, 335.66, 396.64], bold=True)
row += 1
data_row('Embedded Value (EV)', [316.25, 356.34, 423.37, 479.51, 529.89], bold=True)
data_row('EV Operating Earnings (EVOP)', [31.92, 54.88, 50.17, 55.34, 57.02])
data_row('Return on Embedded Value (RoEV)', [0.110, 0.174, 0.141, 0.131, 0.119], scale=1, fmt=RATIO_FMT)
data_row('Growth in EV (y/y)', [0.087, 0.127, 0.188, 0.133, 0.105], scale=1, fmt=RATIO_FMT,
         note='FY2025 EV components (FS/RC/ANW/PVFP/VIF) as originally reported here; AR2026 later reclassified SH-share of MTM from ANW to VIF for the FY2025 comparative (FS->49.97, ANW->119.32, PVFP->370.27, VIF->360.19). Total EV (479.51) unaffected either way.')
row += 2

header('Analysis of Movement in Embedded Value (\u20b9 mn)')
data_row('Opening EV', [230.30, 316.25, 356.34, 423.37, 479.51])
data_row('Expected return on existing business (unwind)', [16.21, 27.08, 30.71, 33.90, 35.54])
data_row('  - at reference rates', [10.24, 12.45, 24.80, None, None])
data_row('  - at expected excess "real world" return over reference rates', [6.37, 14.63, 5.91, None, None])
data_row('Operating assumption changes', [3.09, -1.61, 0.70, -2.54, -2.56])
data_row('VNB added during the period', [16.21, 27.65, 22.27, 23.70, 26.29])
data_row('Operating experience variance - Persistency (and Other, from FY25)', [1.51, 1.43, -0.56, 0.17, -2.64])
data_row('Operating experience variance - Mortality/morbidity', [0.07, 0.22, -2.88, 0.05, 0.23])
data_row('Operating experience variance - Expenses', [0.64, 0.03, 0.00, 0.05, 0.16])
data_row('Operating experience variance - Others', [None, 0.08, -0.08, None, None])
data_row('EV Operating Earnings (EVOP)', [31.92, 54.88, 50.17, 55.34, 57.02], bold=True)
data_row('Economic assumption changes & investment variance', [-4.37, -14.49, 16.91, -0.24, -7.78])
data_row('EV Total Earnings', [27.55, 40.39, 67.08, 55.01, 49.25], bold=True)
data_row('Capital contributions / (dividends paid out)', [-2.36, -0.30, -0.06, 1.04, 1.13])
data_row('Closing EV', [316.25, 356.34, 423.37, 479.51, 529.89], bold=True)
row += 2

header('Value of New Business (VNB) (\u20b9 mn)')
data_row('Value of New Business (VNB)', [21.63, 27.65, 22.27, 23.70, 26.29], bold=True)
data_row('  - Savings', [12.39, 16.78, 10.83, None, None], note='Savings/Protection VNB split no longer disclosed in EV Results from FY2025')
data_row('  - Protection', [9.24, 10.87, 11.44, None, None])
data_row('New Business Margin (VNB/APE)', [0.280, 0.320, 0.246, 0.228, 0.247], scale=1, fmt=RATIO_FMT, bold=True)
row += 1
data_row('Annual Premium Equivalent (APE)', [77.33, 86.40, 90.46, 104.07, 106.41], bold=True)
data_row('  - Single Premium', [90.15, 99.91, 106.51, None, None], note='Single/Regular Premium split of APE (this is New Business Premium, not APE) no longer disclosed from FY2025')
data_row('  - Regular Premium', [68.31, 76.41, 79.81, None, None])
data_row('  - APE Savings', [64.20, 71.36, 75.21, None, None])
data_row('  - APE Protection', [13.13, 15.04, 15.25, None, None])
row += 1
section('Components of VNB - new business')
data_row('Present Value of Future Profits (PVFP), new business', [23.40, 29.58, 24.29, 25.92, 29.33])
data_row('TVFOG, new business', [-0.00, -0.00, -0.00, -0.00, -0.00])
data_row('CRNHR, new business', [-1.10, -1.06, -1.16, -1.36, -2.14])
data_row('Frictional cost of required capital, new business', [-0.67, -0.87, -0.86, -0.86, -0.91])

ws.column_dimensions['A'].width = 58
for j in range(5):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14
ws.column_dimensions['H'].width = 60
ws.freeze_panes = 'B5'

wb.save(PATH)
print('Saved EV Calculation tab. rows used:', row)
