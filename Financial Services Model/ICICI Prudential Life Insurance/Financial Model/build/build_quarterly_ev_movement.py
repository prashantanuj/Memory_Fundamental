# -*- coding: utf-8 -*-
"""Add an ESTIMATED quarterly EV movement walk to the Quarterly tab, mirroring EV Calculation's
"Analysis of Movement in Embedded Value" layout. The company does NOT disclose a quarterly EV
movement breakdown anywhere (no quarterly Unwind, no quarterly experience/economic variance) -
only VNB, VNB margin and APE are genuinely quarter-only disclosed figures, and EV itself is only
disclosed for 2 of the 5 quarters (Q2FY26, Q4FY26, off an investor-presentation chart).

Methodology (all non-VNB lines are an ESTIMATE, not disclosed data): each quarter's share of the
fiscal year's disclosed VNB (quarter-only, already in this tab) is used as an allocation weight to
split that year's ANNUAL Unwind / Operating assumption changes / experience variances / Economic
variance / Capital contributions (from EV Calculation) across its 4 quarters. VNB itself is NOT
allocated - it's the real, already-disclosed quarterly figure, referenced directly. Q1FY27 (the
only known quarter of FY27) is allocated against EV Calculation's FY27E FORECAST annual figures on
the same basis, since no full FY27 actual exists yet.

A comparison row cross-checks the estimated Closing EV against the 2 quarters where EV actually IS
disclosed (Q2FY26, Q4FY26) - the gap shown there is the honest measure of how good this estimate
is; VNB-share is a reasonable but imperfect proxy for how non-VNB items (especially market-driven
Economic variance) actually distribute through a year.

Operates on the already-built workbook in place (load, append, save) - does not touch
build_quarterly.py (which deletes/recreates the sheet)."""
import openpyxl
from openpyxl.styles import Font, PatternFill

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
ws = wb['Quarterly']

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
WHITE_BOLD = Font(bold=True, color='FFFFFF')
BOLD = Font(bold=True)
RED_ITALIC = Font(italic=True, size=9, color='FF0000')
GREY_ITALIC = Font(italic=True, color='808080')
NUM_FMT = '#,##0'
PCT_FMT = '0.0%'

QCOLS = ['B', 'C', 'D', 'E', 'F']
Q_LABELS = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']

TITLE = 'Estimated Quarterly Movement in Embedded Value (\u20b9 mn) - allocated from annual actuals, NOT separately disclosed'
existing = [r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == TITLE]
if existing:
    raise SystemExit(f'Section already present at row {existing[0]} - delete it first to rebuild.')

start = ws.max_row + 3

c = ws.cell(row=start, column=1, value=TITLE)
c.font = WHITE_BOLD
c.fill = HEADER_FILL
for j, ql in enumerate(Q_LABELS):
    c2 = ws.cell(row=start, column=2 + j, value=ql)
    c2.font = WHITE_BOLD
    c2.fill = HEADER_FILL

row = start + 2
ws.cell(row=row, column=1,
        value="Note: the company discloses NO quarterly EV movement breakdown (only VNB/VNB margin/APE are quarter-only, and EV itself is disclosed for Q2FY26 & Q4FY26 only, off a PPT chart). Every line below except 'VNB added' is ESTIMATED by allocating EV Calculation's ANNUAL Unwind/assumption-change/variance/capital lines across quarters using each quarter's share of that year's disclosed VNB as the allocation weight - a reasonable but imperfect proxy, especially for Economic variance (market-driven, not tied to new-business volume). See the cross-check row near the bottom against the 2 quarters where EV IS actually disclosed.").font = RED_ITALIC
row += 2

# Allocation weight = this quarter's VNB / that fiscal year's VNB total (Q1-Q4FY26 vs FY26A;
# Q1FY27 vs FY27E forecast annual, since no full FY27 actual exists yet).
weight_row = row
ws.cell(row=row, column=1, value='Allocation weight (quarter VNB / FY VNB)').font = Font(italic=True)
for col in QCOLS[:4]:
    c = ws[f'{col}{row}']
    c.value = f'={col}104/SUM($B$104:$E$104)'
    c.number_format = PCT_FMT
    c.font = GREY_ITALIC
ws['F' + str(row)] = "=F104/'EV Calculation'!G44"
ws['F' + str(row)].number_format = PCT_FMT
ws['F' + str(row)].font = GREY_ITALIC
row += 2

# Annual source column in EV Calculation for each quarter's fiscal year (F=FY26A for Q1-Q4FY26,
# G=FY27E forecast for Q1FY27).
ANNUAL_COL = {'B': 'F', 'C': 'F', 'D': 'F', 'E': 'F', 'F': 'G'}

opening_row = row
ws.cell(row=row, column=1, value='Opening EV')
row += 1
unwind_row = row
ws.cell(row=row, column=1, value='Expected return on existing business (unwind)')
row += 1
opassum_row = row
ws.cell(row=row, column=1, value='Operating assumption changes')
row += 1
vnb_row = row
ws.cell(row=row, column=1, value='VNB added during the period (actual, quarter-only)')
row += 1
persist_row = row
ws.cell(row=row, column=1, value='Operating experience variance - Persistency')
row += 1
mort_row = row
ws.cell(row=row, column=1, value='Operating experience variance - Mortality/morbidity')
row += 1
exp_row = row
ws.cell(row=row, column=1, value='Operating experience variance - Expenses')
row += 1
evop_row = row
ws.cell(row=row, column=1, value='EV Operating Earnings (EVOP)').font = BOLD
row += 1
econ_row = row
ws.cell(row=row, column=1, value='Economic assumption changes & investment variance')
row += 1
total_earn_row = row
ws.cell(row=row, column=1, value='EV Total Earnings').font = BOLD
row += 1
cap_row = row
ws.cell(row=row, column=1, value='Capital contributions / (dividends paid out)')
row += 1
closing_row = row
ws.cell(row=row, column=1, value='Closing EV (estimated)').font = BOLD
row += 1
roev_row = row
ws.cell(row=row, column=1, value='RoEV, quarter-only (not annualised)').font = Font(italic=True)
row += 2

prev_close_col = None
for col in QCOLS:
    ac = ANNUAL_COL[col]
    w = f'{col}${weight_row}'
    if col == 'B':
        ws[f'{col}{opening_row}'] = "='EV Calculation'!E17"
    else:
        ws[f'{col}{opening_row}'] = f'={prev_close_col}{closing_row}'
    ws[f'{col}{opening_row}'].number_format = NUM_FMT

    ws[f'{col}{unwind_row}'] = f"={w}*'EV Calculation'!{ac}26"
    ws[f'{col}{opassum_row}'] = f"={w}*'EV Calculation'!{ac}29"
    ws[f'{col}{vnb_row}'] = f'={col}104'
    ws[f'{col}{persist_row}'] = f"={w}*'EV Calculation'!{ac}31"
    ws[f'{col}{mort_row}'] = f"={w}*'EV Calculation'!{ac}32"
    ws[f'{col}{exp_row}'] = f"={w}*'EV Calculation'!{ac}33"
    for r in (unwind_row, opassum_row, vnb_row, persist_row, mort_row, exp_row):
        ws[f'{col}{r}'].number_format = NUM_FMT

    ws[f'{col}{evop_row}'] = f'={col}{unwind_row}+{col}{opassum_row}+{col}{vnb_row}+{col}{persist_row}+{col}{mort_row}+{col}{exp_row}'
    ws[f'{col}{evop_row}'].number_format = NUM_FMT
    ws[f'{col}{evop_row}'].font = BOLD

    ws[f'{col}{econ_row}'] = f"={w}*'EV Calculation'!{ac}36"
    ws[f'{col}{econ_row}'].number_format = NUM_FMT

    ws[f'{col}{total_earn_row}'] = f'={col}{evop_row}+{col}{econ_row}'
    ws[f'{col}{total_earn_row}'].number_format = NUM_FMT
    ws[f'{col}{total_earn_row}'].font = BOLD

    ws[f'{col}{cap_row}'] = f"={w}*'EV Calculation'!{ac}38"
    ws[f'{col}{cap_row}'].number_format = NUM_FMT

    ws[f'{col}{closing_row}'] = f'={col}{opening_row}+{col}{total_earn_row}+{col}{cap_row}'
    ws[f'{col}{closing_row}'].number_format = NUM_FMT
    ws[f'{col}{closing_row}'].font = BOLD

    ws[f'{col}{roev_row}'] = f'={col}{evop_row}/{col}{opening_row}'
    ws[f'{col}{roev_row}'].number_format = PCT_FMT
    ws[f'{col}{roev_row}'].font = Font(italic=True)

    prev_close_col = col

row += 1
# ---- Cross-check against the 2 quarters where EV is actually disclosed ----
ws.cell(row=row, column=1, value='Cross-check: Actual disclosed EV (PPT chart, Q2FY26 & Q4FY26 only)').font = Font(italic=True)
for col in QCOLS:
    c = ws[f'{col}{row}']
    c.value = f'={col}136'
    c.number_format = NUM_FMT
    c.font = GREY_ITALIC
check_row = row
row += 1
ws.cell(row=row, column=1, value='Difference: Actual - Estimated (\u20b9 mn)').font = Font(italic=True)
for col in ['C', 'E']:  # only Q2FY26 and Q4FY26 have an actual figure to compare
    c = ws[f'{col}{row}']
    c.value = f'=IF({col}{check_row}="","",{col}{check_row}-{col}{closing_row})'
    c.number_format = NUM_FMT
    c.font = GREY_ITALIC
row += 2

ws.cell(row=row, column=1,
        value='Note: Others variance (nil, folded into Persistency from FY2025 per EV Calculation) is omitted from this walk for the same reason it is in the annual tab.').font = RED_ITALIC

wb.save(PATH)
print(f'Added section at row {start}, table rows {opening_row}-{roev_row}, check rows {check_row}-{check_row+1}.')
