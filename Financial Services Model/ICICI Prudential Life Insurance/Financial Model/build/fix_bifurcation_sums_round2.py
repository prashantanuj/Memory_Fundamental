# -*- coding: utf-8 -*-
"""Round 2 of converting hardcoded 'parent = sum/combination of visible children' rows to
formulas, in P&L BS and EV Calculation (historical columns B:F). Every conversion below was
verified against the live workbook first (see conversation) - only applied where the
reconstructed value ties the existing disclosed figure within a small tolerance. Several
candidates were found to NOT tie (structural data gaps, not modelling errors) and are
deliberately left hardcoded - see the print-out at the end for what was skipped and why.
"""
import openpyxl

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
NUM_FMT = '#,##0'


def set_formula(ws, row, cols, formula_fn):
    for col in cols:
        c = ws[f'{col}{row}']
        c.value = formula_fn(col)
        c.number_format = NUM_FMT


ALL5 = ['B', 'C', 'D', 'E', 'F']

# ---------------- P&L BS ----------------
ws = wb['P&L BS']
set_formula(ws, 28, ['B', 'C', 'D'],
            lambda c: f'={c}10+SUM({c}13:{c}17)+SUM({c}20:{c}22)+SUM({c}25:{c}26)')
set_formula(ws, 37, ALL5, lambda c: f'=SUM({c}31:{c}36)')
set_formula(ws, 47, ALL5, lambda c: f'=SUM({c}40:{c}46)')
set_formula(ws, 49, ALL5, lambda c: f'={c}28-{c}37-{c}47')
set_formula(ws, 52, ALL5, lambda c: f'={c}49+{c}50+{c}51')
set_formula(ws, 69, ALL5, lambda c: f'={c}62+SUM({c}64:{c}67)+{c}68')
set_formula(ws, 79, ['E', 'F'], lambda c: f'=SUM({c}72:{c}78)')
set_formula(ws, 81, ALL5, lambda c: f'={c}69-{c}79')
set_formula(ws, 84, ALL5, lambda c: f'={c}81+{c}82+{c}83')
set_formula(ws, 101, ALL5, lambda c: f'=SUM({c}97:{c}100)')
set_formula(ws, 130, ALL5, lambda c: f'={c}128+{c}129')
set_formula(ws, 133, ALL5, lambda c: f'={c}131+{c}132')
set_formula(ws, 134, ALL5, lambda c: f'={c}130-{c}133')
set_formula(ws, 138, ALL5,
            lambda c: f'={c}120+{c}121+{c}122+{c}123+{c}124+{c}125+{c}134+{c}136+{c}137')

# NOT converted (verified NOT to tie - genuine data-structure gaps, left as disclosed):
#   Row 79 (Total Expenses B, Shareholders') cols B,C,D - reconstructing from rows 72-78 under-
#     states the disclosed total by 17,900-21,600 Rs mn each year; the AR's true FY22A-FY24A
#     Shareholders' expense breakdown evidently includes a component not captured in our 7-line
#     extract for those years (row 76 "Amount Transferred to Policyholders' Account" is 0 for
#     B/C/D but a real, large, disclosed figure for E/F - worth investigating against the AR
#     directly, not something to formula-guess).
#   Row 110 (Policyholders' Funds Sub-Total) all 5 years - rows 107-109 (FVCA/Policy Liabilities/
#     Linked Provision) understate the disclosed sub-total by 81,000-115,000 Rs mn every year -
#     a consistently missing component, not a rounding issue.
#   Row 117 (Total Sources of Funds) all 5 years - reconstructing from 101+104+110+113:116
#     OVERSTATES the disclosed total by exactly the Row 104 Borrowings figure each year (12,000/
#     12,000/12,000/26,000/25,950) - suggests Borrowings may already be embedded in the disclosed
#     Row 110 Policyholders' Funds Sub-Total rather than additive on top of it. Needs the source
#     AR's own Balance Sheet statement to resolve definitively.

# ---------------- EV Calculation ----------------
ws2 = wb['EV Calculation']
set_formula(ws2, 9, ALL5, lambda c: f'={c}7+{c}8')
set_formula(ws2, 15, ALL5, lambda c: f'=SUM({c}11:{c}14)')
set_formula(ws2, 17, ALL5, lambda c: f'={c}9+{c}15')
set_formula(ws2, 35, ['C', 'D'], lambda c: f'={c}26+{c}29+{c}30+SUM({c}31:{c}34)')
set_formula(ws2, 37, ['B', 'C', 'D', 'F'], lambda c: f'={c}35+{c}36')
set_formula(ws2, 39, ['C', 'D', 'F'], lambda c: f'={c}25+{c}37+{c}38')

# NOT converted (verified NOT to tie):
#   Row 35 (EVOP) cols B,E,F - "Others" experience variance (row 34) is blank those years (folded
#     into Persistency from FY2025, and blank in FY22A too), so the 7-line reconstruction is
#     incomplete for those columns; disclosed EVOP total is correct as-is.
#   Row 37 (EV Total Earnings) col E - small ~90 Rs mn gap, likely 2-decimal-Rs-bn source
#     rounding on the underlying disclosed figures; immaterial but left hardcoded rather than
#     showing a value that doesn't exactly match what was reported.
#   Row 39 (Closing EV) col B - large ~60,760 Rs mn gap: FY22A's "Opening EV" (230,300, i.e. the
#     FY21 closing figure) does not roll forward to the disclosed FY22A Closing EV via the visible
#     Unwind/VNB/variance/capital lines - almost certainly an EV-methodology transition/basis
#     change in the year IEV reporting began, not capturable from this table alone. Col E has the
#     same small ~90 rounding gap as row 37 E and is left hardcoded for the same reason.

wb.save(PATH)
print('Done.')
