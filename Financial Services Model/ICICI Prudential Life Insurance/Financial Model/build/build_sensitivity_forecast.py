# -*- coding: utf-8 -*-
"""Add FY27E-FY30E columns to Sensitivity Analysis tab. Stress sensitivities are structural
(a function of product mix/duration, not of the financial-year itself) so they are held flat
at the FY26A level for the forecast period - clearly labelled as a simplifying assumption."""
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
ws = wb['Sensitivity Analysis']

WHITE_BOLD = Font(bold=True, color='FFFFFF')
HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
RED_ITALIC = Font(italic=True, size=9, color='FF0000')

FCOLS = ['G', 'H', 'I', 'J']
FLABELS = ['FY27E', 'FY28E', 'FY29E', 'FY30E']
NOTE_COL = 12  # column L - safely beyond J (the last forecast column). The historical build put
# side-notes in column H (8), which was fine when the sheet stopped at F, but now that FY27E-FY30E
# occupies G:J, H is itself a live forecast column (FY28E) and any note written there silently
# clobbers that value/label. All notes below are relocated here for the same reason.

# Identify BOTH header rows (row 4 and the second "Change in Value of New Business..." header) by
# their column-B value ('FY22A') rather than hardcoding row numbers, so this is robust to the
# sheet layout shifting. These get FY27E-FY30E period labels; every other row gets a `=$F$r` copy.
header_rows = [r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=2).value == 'FY22A']

for hr in header_rows:
    for col, lbl in zip(FCOLS, FLABELS):
        c = ws[f'{col}{hr}']
        c.value = lbl
        c.font = WHITE_BOLD
        c.fill = HEADER_FILL

# Copy F-column value/format to G,H,I,J for every data row (skip blank rows and the header rows -
# a header row also has a text value in F, e.g. 'FY26A', so it would otherwise be wrongly treated
# as a data row here and have its just-set FY27E-FY30E labels overwritten with a '=$F$r' copy).
for r in range(1, ws.max_row + 1):
    if r in header_rows:
        continue
    label = ws.cell(row=r, column=1).value
    fcell = ws.cell(row=r, column=6)
    if label and fcell.value is not None:
        for col in FCOLS:
            c = ws[f'{col}{r}']
            c.value = f'=$F${r}'
            c.number_format = fcell.number_format

# Restore two historical notes that the header-color fix / this same FCOLS-copy loop clobbered by
# landing in column H (FY28E) once the forecast columns were added - moved to NOTE_COL instead.
for r in range(1, ws.max_row + 1):
    label = ws.cell(row=r, column=1).value
    if label and 'Change in Value of New Business' in str(label):
        ws.cell(row=r, column=NOTE_COL,
                value='IMPORTANT: metric changed from FY2025. FY22-FY24 = % change in VNB (rupee value). FY25-FY26 = change in VNB margin (percentage points of VNB/APE). NOT directly comparable across the two eras - see note.').font = RED_ITALIC
    if label and str(label).strip() == 'Mortality/morbidity +10%' and r > 30:
        ws.cell(row=r, column=NOTE_COL,
                value='AR2022 print appears to duplicate the maintenance-expense row here (table-extraction artifact) - verify against AR2022 p.610 before relying on this cell for FY2022.').font = RED_ITALIC

# Note on the base-results memo rows (EV / VNB-margin levels) - link to EV Calculation forecast instead of a flat copy
ws['G6'] = "='EV Calculation'!G17/1000"
ws['H6'] = "='EV Calculation'!H17/1000"
ws['I6'] = "='EV Calculation'!I17/1000"
ws['J6'] = "='EV Calculation'!J17/1000"
for col in FCOLS:
    ws[f'{col}6'].number_format = '#,##0.00'

base_row2 = None
for r in range(1, ws.max_row + 1):
    if ws.cell(row=r, column=1).value and 'Base results' in str(ws.cell(row=r, column=1).value) and r != 6:
        base_row2 = r
        break
if base_row2:
    for col in FCOLS:
        ws[f'{col}{base_row2}'] = f"='EV Calculation'!{col}47"
        ws[f'{col}{base_row2}'].number_format = '0.0%'
    # NOTE_COL (L=12), not column 8 (H) - H is now the FY28E forecast column (FCOLS[1]), and a
    # note written there would silently overwrite the FY28E value just set above.
    ws.cell(row=base_row2, column=NOTE_COL, value='FY27E-FY30E shown as VNB margin (%), matching the FY25A-FY26A basis already used in this row').font = RED_ITALIC

ws.cell(row=2, column=8, value=None)
FLAT_NOTE = 'FY27E-FY30E: stress sensitivities held flat at the FY26A level (structural, duration/mix-driven; company does not publish forward sensitivity guidance).'
# Idempotent: appending at ws.max_row+2 on every rerun previously duplicated this note each time
# the script was run again (e.g. to pick up an unrelated fix) - only add it if not already present.
if not any(ws.cell(row=r, column=1).value == FLAT_NOTE for r in range(1, ws.max_row + 1)):
    note_row = ws.max_row + 2
    ws.cell(row=note_row, column=1, value=FLAT_NOTE).font = RED_ITALIC

for col in FCOLS:
    ws.column_dimensions[col].width = 14
ws.column_dimensions[get_column_letter(NOTE_COL)].width = 70

wb.save(PATH)
print('Saved Sensitivity Analysis forecast columns.')
