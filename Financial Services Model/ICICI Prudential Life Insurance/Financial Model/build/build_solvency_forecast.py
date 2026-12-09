# -*- coding: utf-8 -*-
"""Add FY27E-FY30E columns to SOLVENCY tab. Absolute ASM/RSM are not disclosed in any source
(AR or quarterly Public Disclosures), so a rigorous capital-buildup forecast isn't possible.
Projected as a mild, clearly-labelled convergence from the FY26A actual (227.3%) toward a more
normalised long-run level, reflecting capital consumption as the balance sheet grows - still
comfortably above the 150% regulatory minimum throughout."""
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
ws = wb['SOLVENCY']

WHITE_BOLD = Font(bold=True, color='FFFFFF')
HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
BOLD = Font(bold=True)
RED_ITALIC = Font(italic=True, size=9, color='FF0000')
INPUT_FILL = PatternFill('solid', fgColor='FFF2CC')
RATIO_FMT = '0.0%'
NUM_FMT = '#,##0'

FCOLS = ['G', 'H', 'I', 'J']
FLABELS = ['FY27E', 'FY28E', 'FY29E', 'FY30E']

for col, lbl in zip(FCOLS, FLABELS):
    c = ws[f'{col}4']
    c.value = lbl
    c.font = WHITE_BOLD
    c.fill = HEADER_FILL

# Restore row 15/16 labels: a previous run of this script hardcoded arow=15 without checking what
# was already there, and silently overwrote the historical build's "Memo: Debt-Equity Ratio" (row
# 15) and "Memo: Debt Service Coverage Ratio" (row 16) labels with the drift-assumption text below
# - while leaving their FY25A/FY26A numeric values (0.22/0.19 and 12.74x/10.36x) sitting
# untouched in columns E/F, producing a row that showed a debt-equity number mislabelled as a
# solvency drift assumption. The drift assumption now lives at rows 20-21 instead, well clear of
# this memo block.
ws.cell(row=15, column=1, value='Memo: Debt-Equity Ratio (SEBI LODR, from FY2025)').font = Font(italic=True)
ws.cell(row=16, column=1, value='Memo: Debt Service Coverage Ratio (from FY2025)').font = Font(italic=True)
for col in FCOLS:  # clear stale drift-assumption values left behind in G15:J16 by the old bug
    ws[f'{col}15'] = None
    ws[f'{col}16'] = None

# Row 6 = Actual Solvency Ratio, Row 7 = Regulatory minimum, Row 8 = headroom formula
arow = 20
ws.cell(row=arow, column=1, value='Annual solvency drift assumption (capital consumption from growth)').font = Font(italic=True)
drift_row = arow
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = -0.10
    c.number_format = RATIO_FMT
    c.fill = INPUT_FILL

for col in FCOLS:
    pc = get_column_letter(openpyxl.utils.column_index_from_string(col) - 1)
    ws[f'{col}6'] = f'=MAX({pc}6*(1+{col}${drift_row}),1.60)'
    ws[f'{col}6'].number_format = RATIO_FMT
    ws[f'{col}6'].font = BOLD
    ws[f'{col}7'] = 1.50
    ws[f'{col}7'].number_format = RATIO_FMT
    ws[f'{col}8'] = f'={col}6-{col}7'
    ws[f'{col}8'].number_format = RATIO_FMT

ws.cell(row=arow + 1, column=1,
        value="Note: no ASM/RSM rupee disclosure exists in any source, so this is a directional trend (floored at 160% - well above the 150% regulatory minimum), not a bottom-up capital build. Revisit if/when the company discloses forward solvency guidance.").font = RED_ITALIC

# Memo cross-reference to EV Calculation's Required Capital (RC) - NOT a formula tie-in to the
# Solvency Ratio itself (there is no disclosed ASM/RSM rupee figure to bridge the two), just a
# side-by-side reference so a reader can see both capital-adequacy views together. RC (an EV-
# methodology proxy, grows with EV) and the Solvency headroom (a directional drift, shrinks by
# design) are NOT expected to move in step - different bases, shown together for context only.
memo_row = arow + 3
ws.cell(row=memo_row, column=1, value="Memo: Required Capital (RC) per EV Calculation, \u20b9 mn (different basis - see note)").font = Font(italic=True)
ALLCOLS = ['B', 'C', 'D', 'E', 'F'] + FCOLS
for col in ALLCOLS:
    c = ws[f'{col}{memo_row}']
    c.value = f"='EV Calculation'!{col}8"
    c.number_format = NUM_FMT
    c.font = Font(italic=True, color='808080')
ws.cell(row=memo_row + 1, column=1,
        value="Note: EV Calculation's Required Capital is a modelled % of EV (see that tab's EV Component Split assumptions), not the regulatory Required Solvency Margin (RSM) - IRDAI does not disclose RSM in rupee terms, so this memo is for side-by-side context only, not a reconciliation.").font = RED_ITALIC

for col in FCOLS:
    ws.column_dimensions[col].width = 14

wb.save(PATH)
print('Saved SOLVENCY forecast columns.')
