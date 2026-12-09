# -*- coding: utf-8 -*-
"""Fix a color/formatting irregularity: header-band and section-band rows across P&L BS,
EV Calculation and Sensitivity Analysis were only ever colored/labelled through column F
(FY22A-FY26A, the historical build), never extended into the FY27E-FY30E forecast columns
(G:J) added later by the *_forecast.py scripts (which only touched the top-of-sheet row 4
header, not secondary section/sub-header rows). This scans each tab for any row where column F
carries the header-blue (1F4E78) or section-blue (D9E1F2) fill but column G does not, and
extends that same fill (plus, for header rows carrying FY22A..FY26A text labels, the
FY27E..FY30E labels themselves) through column J. Operates on the already-built workbook in
place - does NOT delete/recreate any sheet, so it will not disturb manual formatting edits made
directly in Excel."""
import openpyxl
from openpyxl.styles import Font, PatternFill

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
SECTION_FILL = PatternFill('solid', fgColor='D9E1F2')
WHITE_BOLD = Font(bold=True, color='FFFFFF')

FCOLS = ['G', 'H', 'I', 'J']
FLABELS = ['FY27E', 'FY28E', 'FY29E', 'FY30E']
TABS = ['P&L BS', 'EV Calculation', 'Sensitivity Analysis']


def rgb6(color):
    if color is None or color.rgb is None or not isinstance(color.rgb, str):
        return None
    return color.rgb[-6:].upper()


header_fixed = []
section_fixed = []

for tab in TABS:
    ws = wb[tab]
    for r in range(1, ws.max_row + 1):
        f_fill = rgb6(ws.cell(row=r, column=6).fill.fgColor)
        g_fill = rgb6(ws.cell(row=r, column=7).fill.fgColor)
        if f_fill == '1F4E78' and g_fill != '1F4E78':
            b_val = ws.cell(row=r, column=2).value
            if b_val == 'FY22A':
                for col, lbl in zip(FCOLS, FLABELS):
                    c = ws[f'{col}{r}']
                    c.value = lbl
                    c.font = WHITE_BOLD
                    c.fill = HEADER_FILL
                header_fixed.append((tab, r))
        elif f_fill == 'D9E1F2' and g_fill != 'D9E1F2':
            for col in FCOLS:
                ws[f'{col}{r}'].fill = SECTION_FILL
            section_fixed.append((tab, r))

wb.save(PATH)
print('Header rows extended (tab, row):', header_fixed)
print('Section rows extended (tab, row):', section_fixed)
