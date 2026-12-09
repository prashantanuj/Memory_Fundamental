# -*- coding: utf-8 -*-
"""Add FY27E-FY30E forecast columns (G,H,I,J) to EV Calculation tab.
Standard EV roll-forward: Closing EV = Opening EV + unwind (return on in-force at an assumed
unwind rate) + VNB added (from an APE growth and VNB margin assumption) - dividends paid out,
with operating/economic assumption variances assumed nil in the forecast (a common simplifying
convention since these are not predictable ex-ante)."""
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter, column_index_from_string

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
ws = wb['EV Calculation']

BOLD = Font(bold=True)
INPUT_FILL = PatternFill('solid', fgColor='FFF2CC')
HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
WHITE_BOLD = Font(bold=True, color='FFFFFF')
RED_ITALIC = Font(italic=True, size=9, color='FF0000')
NUM_FMT = '#,##0'
PCT_FMT = '0.0%'

FCOLS = ['G', 'H', 'I', 'J']
FLABELS = ['FY27E', 'FY28E', 'FY29E', 'FY30E']

for col, lbl in zip(FCOLS, FLABELS):
    c = ws[f'{col}4']
    c.value = lbl
    c.font = WHITE_BOLD
    c.fill = HEADER_FILL


def prev_col(col):
    return get_column_letter(column_index_from_string(col) - 1)


# ---------------- Assumptions block ----------------
# Historical columns (C-F = FY23A-FY26A; B=FY22A has no prior year so left blank) show the
# ACTUAL ratio implied by that year's own reported figures, so the forward assumption can be
# set with the historical trend visible alongside it, not in isolation.
HCOLS = ['C', 'D', 'E', 'F']

arow = 62
ws.cell(row=arow, column=1, value='FORECAST ASSUMPTIONS (FY27E-FY30E) - historical actuals shown alongside for context').font = BOLD
arow += 1
ws.cell(row=arow, column=1, value='APE growth rate (YoY)')
ape_growth_row = arow
for col in HCOLS:
    pc = prev_col(col)
    c = ws[f'{col}{arow}']
    c.value = f'={col}49/{pc}49-1'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
ape_growth_vals = [0.13, 0.13, 0.12, 0.12]
for col, v in zip(FCOLS, ape_growth_vals):
    c = ws[f'{col}{arow}']
    c.value = v
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='New Business Margin (VNB/APE)')
nbm_row = arow
for col in HCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}44/{col}49'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
nbm_vals = [0.26, 0.26, 0.26, 0.26]
for col, v in zip(FCOLS, nbm_vals):
    c = ws[f'{col}{arow}']
    c.value = v
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Unwind rate (% of Opening EV)')
unwind_row = arow
for col in HCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}26/{col}25'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
unwind_vals = [0.08, 0.08, 0.08, 0.08]
for col, v in zip(FCOLS, unwind_vals):
    c = ws[f'{col}{arow}']
    c.value = v
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1,
        value='Note: Operating assumption changes, experience variance and economic/investment variance are assumed NIL in the forecast (a common simplifying convention) - EVOP = Unwind + VNB only. Capital outflow = dividends paid per P&L BS forecast.').font = RED_ITALIC
arow += 2

# ---- Components-of-EV split (rows 7-15): each component held at its own FY22A-FY26A average
# ratio to EV (historical actual ratio shown alongside for context, same convention as above).
# FC (Frictional Cost of Required Capital) is deliberately NOT an independent input - it is the
# smallest, most stable component historically (-0.99% to -1.05% of EV, a tight band) and is
# instead solved as the balancing item, so ANW+VIF ties EXACTLY to the Closing EV from the
# roll-forward above (row 39) rather than approximately (the 5 independent ratios alone sum to
# ~100.0% but not exactly, on historical rounding). ASM/RSM absolutes are not IRDAI-disclosed
# (only the solvency ratio is - see SOLVENCY tab), so Required Capital cannot be tied to a
# published regulatory figure and is set as a ratio to EV instead, same as the other components.
BCOLS = ['B', 'C', 'D', 'E', 'F']
ws.cell(row=arow, column=1, value='EV COMPONENT SPLIT (% of EV) - historical actuals shown alongside for context').font = BOLD
arow += 1
ws.cell(row=arow, column=1, value='Free surplus (FS), % of EV')
fs_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}7/{col}17'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.110
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Required capital (RC), % of EV')
rc_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}8/{col}17'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.158
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Present Value of Future Profits (PVFP), % of EV')
pvfp_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}11/{col}17'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.757
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Time Value of Financial Options & Guarantees (TVFOG), % of EV')
tvfog_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}12/{col}17'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = -0.001
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Cost of Residual Non-Hedgeable Risks (CRNHR), % of EV')
crnhr_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}13/{col}17'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = -0.013
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1,
        value='Note: Frictional Cost of Required Capital (FC) is solved as the balancing item = EV - ANW - PVFP - TVFOG - CRNHR, so that Adjusted Net Worth + Value of In-Force ties exactly to the Closing EV computed in the roll-forward above. All five ratios above are editable inputs.').font = RED_ITALIC
arow += 2

# ---- Components-of-VNB split (rows 56-59): unlike the Savings/Protection VNB split and the
# Single/Regular Premium APE split (rows 45/46/50-53), which the company stopped disclosing from
# FY2025 and so are left blank throughout (including the FY25A/FY26A actuals - not forecastable
# off stale pre-FY2025 data), PVFP/TVFOG/CRNHR/FC-new-business ARE disclosed for all 5 historical
# years and sum exactly to VNB, so they can be projected the same way as the EV component split
# above: each held at its own FY22A-FY26A average ratio to VNB, with FC-new-business (the
# smallest, most stable component, -3.1% to -3.9% of VNB) solved as the balancing item so the
# four rows tie exactly to VNB (row 44).
ws.cell(row=arow, column=1, value='VNB COMPONENT SPLIT (% of VNB) - historical actuals shown alongside for context').font = BOLD
arow += 1
ws.cell(row=arow, column=1, value='PVFP, new business, % of VNB')
pvfp_nb_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}56/{col}44'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 1.091
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='TVFOG, new business, % of VNB')
tvfog_nb_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}57/{col}44'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.0
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='CRNHR, new business, % of VNB')
crnhr_nb_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}58/{col}44'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = -0.056
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1,
        value='Note: Frictional cost of required capital, new business is solved as the balancing item = VNB - PVFP(nb) - TVFOG(nb) - CRNHR(nb). Savings/Protection VNB split and Single/Regular Premium APE split are NOT projected - the company stopped disclosing these from FY2025 (see notes on those rows), so there is no reliable recent ratio to hold forward.').font = RED_ITALIC

# ---------------- VNB / APE (rows 44-49) ----------------
for col in FCOLS:
    pc = prev_col(col)
    ws[f'{col}49'] = f'={pc}49*(1+{col}${ape_growth_row})'
    ws[f'{col}49'].number_format = NUM_FMT
    ws[f'{col}47'] = f'={col}${nbm_row}'
    ws[f'{col}47'].number_format = PCT_FMT
    ws[f'{col}44'] = f'={col}49*{col}47'
    ws[f'{col}44'].number_format = NUM_FMT
    ws[f'{col}44'].font = BOLD
    for r in (45, 46, 50, 51, 52, 53):
        ws[f'{col}{r}'] = None
    ws[f'{col}56'] = f'={col}44*{col}${pvfp_nb_pct_row}'
    ws[f'{col}57'] = f'={col}44*{col}${tvfog_nb_pct_row}'
    ws[f'{col}58'] = f'={col}44*{col}${crnhr_nb_pct_row}'
    ws[f'{col}59'] = f'={col}44-{col}56-{col}57-{col}58'
    for r in (56, 57, 58, 59):
        ws[f'{col}{r}'].number_format = NUM_FMT

# ---- Movement-in-EV split assumptions: the unwind reference-rate/excess-return split (rows
# 27-28) and the four experience-variance lines (rows 29, 31-33) were held at a flat 0 in the
# forecast (a common simplifying convention for genuinely unpredictable items), but all five have
# a real, disclosed historical pattern that can instead be projected off a historical average -
# same treatment as everywhere else in this model.
arow += 2
ws.cell(row=arow, column=1, value='MOVEMENT-IN-EV SPLIT ASSUMPTIONS - historical actuals shown alongside for context').font = BOLD
arow += 1
ws.cell(row=arow, column=1, value='  - at reference rates, % of unwind (row 26)')
ref_share_row = arow
for col in ['B', 'C', 'D']:  # only FY22A-FY24A split this - not disclosed FY25A/FY26A (see row 27/28 note)
    c = ws[f'{col}{arow}']
    c.value = f'={col}27/({col}27+{col}28)'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.628
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Operating assumption changes, % of Opening EV')
opassum_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}29/{col}25'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = -0.0002
    c.number_format = '0.00%'
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Operating experience variance - Persistency, % of Opening EV')
persist_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}31/{col}25'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.0009
    c.number_format = '0.00%'
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Operating experience variance - Mortality/morbidity, % of Opening EV')
mort_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}32/{col}25'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = -0.0013
    c.number_format = '0.00%'
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Operating experience variance - Expenses, % of Opening EV')
exp_pct_row = arow
for col in BCOLS:
    c = ws[f'{col}{arow}']
    c.value = f'={col}33/{col}25'
    c.number_format = PCT_FMT
    c.font = Font(italic=True, color='808080')
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.0007
    c.number_format = '0.00%'
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1,
        value='Note: reference-rate/excess-return split uses the FY22A-FY24A average share (last disclosed - the company stopped publishing this split from FY2025, and reference-rate moves are inherently not forecastable, so this is a stale-but-only-available proxy). Operating assumption changes and the three experience-variance lines are each held at their own FY22A-FY26A average ratio to Opening EV (all tiny, <0.15% - these are by nature small unpredictable deviations, not a directional forecast). "Others" (row 34) stays nil - the company folded it into the Persistency line from FY2025 (see row label) and it no longer exists as a separate item to project. Economic assumption changes & investment variance (row 36) remains nil - a market-driven item with no forecastable direction.').font = RED_ITALIC

# ---------------- Movement in EV (rows 25-39) ----------------
for col in FCOLS:
    pc = prev_col(col)
    ws[f'{col}25'] = f'={pc}17'
    ws[f'{col}25'].number_format = NUM_FMT
    ws[f'{col}26'] = f'={col}25*{col}${unwind_row}'
    ws[f'{col}26'].number_format = NUM_FMT
    ws[f'{col}27'] = f'={col}26*{col}${ref_share_row}'
    ws[f'{col}28'] = f'={col}26-{col}27'
    ws[f'{col}29'] = f'={col}25*{col}${opassum_pct_row}'
    ws[f'{col}31'] = f'={col}25*{col}${persist_pct_row}'
    ws[f'{col}32'] = f'={col}25*{col}${mort_pct_row}'
    ws[f'{col}33'] = f'={col}25*{col}${exp_pct_row}'
    ws[f'{col}34'] = 0
    for r in (27, 28, 29, 31, 32, 33, 34):
        ws[f'{col}{r}'].number_format = NUM_FMT
    ws[f'{col}30'] = f'={col}44'
    ws[f'{col}30'].number_format = NUM_FMT
    ws[f'{col}35'] = f'={col}26+{col}29+{col}30+SUM({col}31:{col}34)'
    ws[f'{col}35'].number_format = NUM_FMT
    ws[f'{col}35'].font = BOLD
    ws[f'{col}36'] = 0
    ws[f'{col}36'].number_format = NUM_FMT
    ws[f'{col}37'] = f'={col}35+{col}36'
    ws[f'{col}37'].number_format = NUM_FMT
    ws[f'{col}37'].font = BOLD
    ws[f'{col}38'] = f"=-'P&L BS'!{col}89"
    ws[f'{col}38'].number_format = NUM_FMT
    ws[f'{col}39'] = f'={col}25+{col}37+{col}38'
    ws[f'{col}39'].number_format = NUM_FMT
    ws[f'{col}39'].font = BOLD

# ---------------- Components of EV (rows 7-20) ----------------
# FS, RC, PVFP, TVFOG, CRNHR are each = the assumption ratio above x EV (row 39, the roll-forward
# Closing EV). FC is the balancing item. ANW = FS+RC and VIF = PVFP+TVFOG+CRNHR+FC exactly as in
# the historical build, so EV (row 17) = ANW+VIF is a genuine formula, and it reproduces row 39
# by construction (not a separate, potentially-divergent estimate).
for col in FCOLS:
    ws[f'{col}7'] = f'={col}39*{col}${fs_pct_row}'
    ws[f'{col}8'] = f'={col}39*{col}${rc_pct_row}'
    ws[f'{col}9'] = f'={col}7+{col}8'
    ws[f'{col}9'].font = BOLD
    ws[f'{col}11'] = f'={col}39*{col}${pvfp_pct_row}'
    ws[f'{col}12'] = f'={col}39*{col}${tvfog_pct_row}'
    ws[f'{col}13'] = f'={col}39*{col}${crnhr_pct_row}'
    ws[f'{col}14'] = f'={col}39-{col}9-{col}11-{col}12-{col}13'
    ws[f'{col}15'] = f'=SUM({col}11:{col}14)'
    ws[f'{col}15'].font = BOLD
    for r in (7, 8, 9, 11, 12, 13, 14, 15):
        ws[f'{col}{r}'].number_format = NUM_FMT
    ws[f'{col}17'] = f'={col}9+{col}15'
    ws[f'{col}17'].number_format = NUM_FMT
    ws[f'{col}17'].font = BOLD
    ws[f'{col}18'] = f'={col}35'
    ws[f'{col}18'].number_format = NUM_FMT
    ws[f'{col}19'] = f'={col}18/{col}25'
    ws[f'{col}19'].number_format = PCT_FMT
    pc = prev_col(col)
    ws[f'{col}20'] = f'={col}17/{pc}17-1'
    ws[f'{col}20'].number_format = PCT_FMT

# Restore historical notes that lived in column H (8) - fine when the sheet stopped at F, but H
# is now the FY28E forecast column (FCOLS[1]) and this script's own row 20/45/50 formulas (and the
# None-blanking of 45/46/50-53) silently clobbered them. Relocated to column L, safely beyond J.
NOTE_COL = 12
ws.cell(row=20, column=NOTE_COL,
        value='FY2025 EV components (FS/RC/ANW/PVFP/VIF) as originally reported here; AR2026 later reclassified SH-share of MTM from ANW to VIF for the FY2025 comparative (FS->49.97, ANW->119.32, PVFP->370.27, VIF->360.19). Total EV (479.51) unaffected either way.').font = RED_ITALIC
ws.cell(row=45, column=NOTE_COL,
        value='Savings/Protection VNB split no longer disclosed in EV Results from FY2025').font = RED_ITALIC
ws.cell(row=50, column=NOTE_COL,
        value='Single/Regular Premium split of APE (this is New Business Premium, not APE) no longer disclosed from FY2025').font = RED_ITALIC
ws.column_dimensions[get_column_letter(NOTE_COL)].width = 70

for col in FCOLS:
    ws.column_dimensions[col].width = 14

wb.save(PATH)
print('Saved EV Calculation forecast columns.')
