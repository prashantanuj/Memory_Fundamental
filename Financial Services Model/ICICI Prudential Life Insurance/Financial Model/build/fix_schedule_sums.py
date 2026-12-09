# -*- coding: utf-8 -*-
"""Convert the Schedule tab's Par/NonPar/Linked/Grand Total rows from hardcoded IRDAI-disclosed
values to SUM() formulas over their own segment rows, wherever the sum verifiably ties to the
disclosed total. Operates on the already-built workbook in place (load, patch, save) - does NOT
touch build_schedule.py, which creates a brand-new standalone workbook and would overwrite the
entire model (every other tab, plus any manual formatting) if it were ever rerun.

Block layout (confirmed from the live sheet): each metric's 18-segment block starts at the row
labelled '    Par Life' (4-space indent) and runs for 18 rows:
  +0..+3  Par Life/Pension/Health/Variable      -> +4  Par Total
  +5..+9  NonPar Life/Annuity/Pension/Health/Variable -> +10 NonPar Total
  +11..+15 Linked Life/Annuity/Pension/Health/Variable -> +16 Linked Total
  +17 Grand Total = Par Total + NonPar Total + Linked Total
"""
import openpyxl
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
ws = wb['Schedule']

COLS = ['B', 'C', 'D', 'E', 'F']
TOL = 0.05  # Rs mn - allows for float rounding noise from the Lakh->Mn scale conversion

block_starts = []
for r in range(1, ws.max_row + 1):
    v = ws.cell(row=r, column=1).value
    if v is not None and str(v).strip() == 'Par Life':
        block_starts.append(r)

converted = 0
skipped = []
for start in block_starts:
    par_children = range(start, start + 4)       # +0..+3
    nonpar_children = range(start + 5, start + 10)  # +5..+9
    linked_children = range(start + 11, start + 16)  # +11..+15
    par_total_row = start + 4
    nonpar_total_row = start + 10
    linked_total_row = start + 16
    grand_total_row = start + 17

    def try_sum(total_row, child_rows, col, label_row=start):
        global converted
        children_vals = [ws.cell(row=cr, column=openpyxl.utils.column_index_from_string(col)).value for cr in child_rows]
        if any(v is None for v in children_vals):
            skipped.append((label_row, total_row, col, 'missing child'))
            return
        existing = ws.cell(row=total_row, column=openpyxl.utils.column_index_from_string(col)).value
        if existing is None:
            skipped.append((label_row, total_row, col, 'no existing total'))
            return
        if isinstance(existing, str):  # already a formula from a prior run
            return
        s = sum(children_vals)
        if abs(s - existing) > TOL:
            skipped.append((label_row, total_row, col, f'mismatch: sum={s:.2f} vs disclosed={existing:.2f}'))
            return
        c = ws[f'{col}{total_row}']
        c.value = f'=SUM({col}{child_rows.start}:{col}{child_rows.stop - 1})'
        converted += 1

    for col in COLS:
        try_sum(par_total_row, par_children, col)
        try_sum(nonpar_total_row, nonpar_children, col)
        try_sum(linked_total_row, linked_children, col)

    # Grand Total = Par Total + NonPar Total + Linked Total
    for col in COLS:
        p = ws[f'{col}{par_total_row}'].value
        n = ws[f'{col}{nonpar_total_row}'].value
        l = ws[f'{col}{linked_total_row}'].value
        g_existing = ws[f'{col}{grand_total_row}'].value
        # p/n/l may now be formulas (strings) - re-derive their numeric value from the children instead
        def numeric_total(total_row, child_rows):
            vals = [ws.cell(row=cr, column=openpyxl.utils.column_index_from_string(col)).value for cr in child_rows]
            if any(v is None for v in vals):
                return None
            return sum(vals)
        pn = numeric_total(par_total_row, par_children)
        nn = numeric_total(nonpar_total_row, nonpar_children)
        ln = numeric_total(linked_total_row, linked_children)
        if pn is None or nn is None or ln is None or g_existing is None or isinstance(g_existing, str):
            skipped.append((start, grand_total_row, col, 'missing component for grand total'))
            continue
        s = pn + nn + ln
        if abs(s - g_existing) > TOL:
            skipped.append((start, grand_total_row, col, f'mismatch: sum={s:.2f} vs disclosed={g_existing:.2f}'))
            continue
        ws[f'{col}{grand_total_row}'] = f'={col}{par_total_row}+{col}{nonpar_total_row}+{col}{linked_total_row}'
        converted += 1

wb.save(PATH)
print(f'Blocks found: {len(block_starts)}')
print(f'Cells converted to SUM formulas: {converted}')
print(f'Cells left as-is (could not verify a clean tie): {len(skipped)}')
for s in skipped[:60]:
    print('  skip:', s)
