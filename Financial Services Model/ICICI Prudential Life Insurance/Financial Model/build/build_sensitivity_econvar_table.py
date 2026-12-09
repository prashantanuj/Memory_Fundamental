# -*- coding: utf-8 -*-
"""Add a third table to Sensitivity Analysis: sensitivity of "Economic assumption changes &
investment variance" (EV Calculation row 36), which is held at nil in the FY27E-FY30E base case
(no single market outcome can be assumed as the 'central' forecast). This table answers "what
WOULD move that line, and by how much" by reusing this tab's own existing EV %-sensitivities for
the genuinely economic/market scenarios (Reference rates +-100bps, Equity values +-10% - NOT the
operating ones like expenses/persistency/mortality/tax, which don't belong in an "economic
assumption & investment variance" bucket) and applying them to EV Calculation's Opening EV for
each year, in Rs mn - the same unit row 36 itself is expressed in.

Operates on the already-built workbook in place (load, append rows, save) - does not touch
build_sensitivity.py (which deletes/recreates the sheet and would wipe manual formatting)."""
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
ws = wb['Sensitivity Analysis']

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
WHITE_BOLD = Font(bold=True, color='FFFFFF')
BOLD = Font(bold=True)
RED_ITALIC = Font(italic=True, size=9, color='FF0000')
GREY_ITALIC = Font(italic=True, color='808080')
NUM_FMT = '#,##0'

ALLCOLS = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J']
YEAR_LABELS = ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']

TABLE_TITLE = 'Sensitivity of Economic Assumption Changes & Investment Variance (₹ mn)'
existing = [r for r in range(1, ws.max_row + 1) if ws.cell(row=r, column=1).value == TABLE_TITLE]
if existing:
    raise SystemExit(f'Table already present at row {existing[0]} - not appending a duplicate. '
                      f'Delete it first if you want to rebuild it.')

start = ws.max_row + 3  # leave a clean gap after the existing note at row 44

# ---- Header (one row: title + year labels, matching this tab's own convention) ----
c = ws.cell(row=start, column=1,
            value='Sensitivity of Economic Assumption Changes & Investment Variance (\u20b9 mn)')
c.font = WHITE_BOLD
c.fill = HEADER_FILL
for j, yl in enumerate(YEAR_LABELS):
    c2 = ws.cell(row=start, column=2 + j, value=yl)
    c2.font = WHITE_BOLD
    c2.fill = HEADER_FILL

row = start + 2

# ---- Memo: actual disclosed variance (EV Calculation row 36) for context ----
ws.cell(row=row, column=1, value='Actual Economic Assumption Changes & Investment Variance (\u20b9 mn) - memo').font = Font(italic=True)
for col in ALLCOLS:
    c = ws[f'{col}{row}']
    c.value = f"='EV Calculation'!{col}36"
    c.number_format = NUM_FMT
    c.font = GREY_ITALIC
row += 2

# ---- Scenario rows: this tab's own EV %-sensitivity (rows 8/9/19/20) x EV Calculation's
# Opening EV (row 25) for the same year, giving the Rs mn swing that scenario would imply on
# THIS specific line. Historical columns show what the shock WOULD have implied, next to the
# actual memo row above, for comparison; forecast columns show what it would imply against the
# projected Opening EV.
scenarios = [
    ('Reference rates +100 bps', 8),
    ('Reference rates -100 bps', 9),
    ('Equity values +10%', 19),
    ('Equity values -10%', 20),
]
for label, sens_row in scenarios:
    ws.cell(row=row, column=1, value=label)
    for col in ALLCOLS:
        c = ws[f'{col}{row}']
        c.value = f"='EV Calculation'!{col}25*{col}{sens_row}"
        c.number_format = NUM_FMT
    row += 1
row += 1

ws.cell(row=row, column=1,
        value="Note: derived, not separately disclosed - this tab's own EV %-sensitivities for the two genuinely economic/market scenarios (Reference rates, Equity values - excluding the operating ones like expenses/persistency/mortality/tax, which aren't 'economic assumption & investment variance') applied to EV Calculation's Opening EV each year. Shows the Rs mn swing those scenarios would imply on that specific movement-in-EV line, which is held at nil in the FY27E-FY30E base case since no single market outcome can be assumed as the central forecast (see EV Calculation tab note).").font = RED_ITALIC

for col in ALLCOLS:
    ws.column_dimensions[col].width = 14

wb.save(PATH)
print(f'Added table at row {start}, data rows {start+2}-{row-2}.')
