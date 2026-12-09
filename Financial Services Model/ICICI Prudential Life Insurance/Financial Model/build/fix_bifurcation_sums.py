# -*- coding: utf-8 -*-
"""Convert remaining hardcoded 'parent = sum of visible children' rows to SUM formulas, in
EV Calculation and Quarterly. Operates on the already-built workbook in place - does not touch
build_ev.py / build_quarterly.py (which delete+recreate their sheets and would wipe manual
formatting if rerun).

Only converts a cell where the children's sum ties the existing disclosed total within a small
tolerance; where a year's split isn't disclosed (blank children) or the source disclosure itself
has a rounding mismatch (common when a crore-rounded regulatory table is summed), the original
disclosed total is left as-is rather than showing a value that would deviate from what the
company actually reported for that period.
"""
import openpyxl

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)

TOL = 0.5


def convert(ws, total_row, child_rows, cols, label=''):
    done, skipped = [], []
    for col in cols:
        existing = ws[f'{col}{total_row}'].value
        children = [ws[f'{col}{r}'].value for r in child_rows]
        if existing is None or isinstance(existing, str):
            skipped.append((col, 'no numeric total to replace'))
            continue
        if any(v is None for v in children):
            skipped.append((col, 'missing child'))
            continue
        s = sum(children)
        if abs(s - existing) > TOL:
            skipped.append((col, f'mismatch: sum={s} vs disclosed={existing}'))
            continue
        ref = f'{col}{child_rows[0]}:{col}{child_rows[-1]}' if child_rows == list(range(child_rows[0], child_rows[-1] + 1)) else '+'.join(f'{col}{r}' for r in child_rows)
        c = ws[f'{col}{total_row}']
        c.value = f'=SUM({ref})' if ':' in ref else f'={ref}'
        done.append(col)
    print(f'{label} row {total_row}: converted {done}, skipped {skipped}')


# ---- EV Calculation ----
ws = wb['EV Calculation']
ALLCOLS = ['B', 'C', 'D', 'E', 'F']
# VNB (row 44) = PVFP(nb) + TVFOG(nb) + CRNHR(nb) + FC(nb) (rows 56-59) - this decomposition has
# full data coverage for all 5 historical years (unlike the Savings/Protection split at rows
# 45-46, which only exists through FY24A), so it's the more robust identity to formula-ize.
convert(ws, 44, [56, 57, 58, 59], ALLCOLS, 'EV Calc VNB')
# APE (row 49) = APE Savings (52) + APE Protection (53) - only disclosed through FY24A (B,C,D);
# Single/Regular Premium (rows 50-51) are a DIFFERENT total (New Business Premium, not APE - see
# the existing note) and deliberately excluded from any sum into APE.
convert(ws, 49, [52, 53], ['B', 'C', 'D'], 'EV Calc APE')
# Unwind (row 26) = at-reference-rates (27) + at-excess-real-return (28). FY22A (col B) has a
# disclosed ~400 rounding mismatch between the split and the reported total (a source-data quirk,
# not a modelling error), so only FY23A/FY24A (C,D) convert; FY25A/FY26A have no split disclosed.
convert(ws, 26, [27, 28], ['C', 'D'], 'EV Calc Unwind')

# ---- Quarterly ----
ws2 = wb['Quarterly']
# APE (row 107) = Linked + Non-linked(Savings) + Annuity + Group funds + Protection (108-112).
# Ties exactly for Q1FY26/Q3FY26/Q4FY26 (B/D/E); Q2FY26 and Q1FY27 (C/F) have a 1-crore rounding
# mismatch in the source disclosure and are left as the disclosed total.
convert(ws2, 107, [108, 109, 110, 111, 112], ['B', 'D', 'E'], 'Quarterly APE')

wb.save(PATH)
print('Saved.')
