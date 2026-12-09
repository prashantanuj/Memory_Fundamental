# -*- coding: utf-8 -*-
"""Add FY27E-FY30E forecast columns (G,H,I,J) to P&L BS tab, driven by an assumptions block
so the user can flex growth/ratio inputs. Simple, transparent, formula-driven - matches the
old model's own house style (flat-growth premium assumption, ratios held flat at last actual)."""
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
ws = wb['P&L BS']

BOLD = Font(bold=True)
INPUT_FILL = PatternFill('solid', fgColor='FFF2CC')
HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
WHITE_BOLD = Font(bold=True, color='FFFFFF')
NUM_FMT = '#,##0'
PCT_FMT = '0.0%'

FCOLS = ['G', 'H', 'I', 'J']
FLABELS = ['FY27E', 'FY28E', 'FY29E', 'FY30E']

for j, (col, lbl) in enumerate(zip(FCOLS, FLABELS)):
    c = ws[f'{col}4']
    c.value = lbl
    c.font = WHITE_BOLD
    c.fill = HEADER_FILL


def prev_col_early(col):
    return get_column_letter(openpyxl.utils.column_index_from_string(col) - 1)


GREY_ITALIC = Font(italic=True, color='808080')
# Historical columns: B=FY22A has no prior year, so growth/avg-investment ratios (which need a
# prior-year reference) are only shown for C-F (FY23A-FY26A); same-year ratios (no prior needed)
# are shown for all of B-F (FY22A-FY26A).
HCOLS_GROWTH = ['C', 'D', 'E', 'F']
HCOLS_RATIO = ['B', 'C', 'D', 'E', 'F']

# ---------------- Assumptions block (placed far below the statement, rows 150+) ----------------
arow = 150
ws.cell(row=arow, column=1, value='FORECAST ASSUMPTIONS (FY27E-FY30E) - historical actuals shown alongside for context').font = BOLD
arow += 1
ws.cell(row=arow, column=1, value='Premium growth rate (YoY)')
prem_growth_row = arow
for col in HCOLS_GROWTH:
    pc = prev_col_early(col)
    c = ws[f'{col}{arow}']
    c.value = f'={col}7/{pc}7-1'
    c.number_format = PCT_FMT
    c.font = GREY_ITALIC
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.12
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Investment income growth rate (proxy: tracks book growth)')
inv_growth_row = arow
for col in HCOLS_GROWTH:
    pc = prev_col_early(col)
    c = ws[f'{col}{arow}']
    c.value = f'={col}13/{pc}13-1'
    c.number_format = PCT_FMT
    c.font = GREY_ITALIC
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.12
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value='Dividend payout ratio (of PAT)')
payout_row = arow
for col in HCOLS_RATIO:
    c = ws[f'{col}{arow}']
    c.value = f'={col}89/{col}84'
    c.number_format = PCT_FMT
    c.font = GREY_ITALIC
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.10
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1

# Investment gains/losses/revaluation/amortisation (rows 14-17) as a % of average Policyholders'+
# Linked investments, defaults set to each line's own FY23A-FY26A historical average ratio (a
# 4-year average smooths the (d) mark-to-market line, which swings +8.4%/-5.2% of book year to
# year on linked-fund equity/bond market movements and cannot be directionally forecast).
ws.cell(row=arow, column=1, value="(b) Profit on sale/redemption, % of avg. PH+Linked investments")
profit_sale_row = arow
for col in HCOLS_GROWTH:
    pc = prev_col_early(col)
    avg_inv_h = f"AVERAGE('P&L BS'!{pc}121+'P&L BS'!{pc}122,'P&L BS'!{col}121+'P&L BS'!{col}122)"
    c = ws[f'{col}{arow}']
    c.value = f'={col}14/({avg_inv_h})'
    c.number_format = PCT_FMT
    c.font = GREY_ITALIC
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.0594
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value="(c) Loss on sale/redemption, % of avg. PH+Linked investments")
loss_sale_row = arow
for col in HCOLS_GROWTH:
    pc = prev_col_early(col)
    avg_inv_h = f"AVERAGE('P&L BS'!{pc}121+'P&L BS'!{pc}122,'P&L BS'!{col}121+'P&L BS'!{col}122)"
    c = ws[f'{col}{arow}']
    c.value = f'={col}15/({avg_inv_h})'
    c.number_format = PCT_FMT
    c.font = GREY_ITALIC
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = -0.0079
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value="(d) Revaluation/fair value change, % of avg. PH+Linked investments")
reval_row = arow
for col in HCOLS_GROWTH:
    pc = prev_col_early(col)
    avg_inv_h = f"AVERAGE('P&L BS'!{pc}121+'P&L BS'!{pc}122,'P&L BS'!{col}121+'P&L BS'!{col}122)"
    c = ws[f'{col}{arow}']
    c.value = f'={col}16/({avg_inv_h})'
    c.number_format = PCT_FMT
    c.font = GREY_ITALIC
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = -0.0089
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1, value="(e) Amortisation of premium/discount, % of avg. PH+Linked investments")
amort_row = arow
for col in HCOLS_GROWTH:
    pc = prev_col_early(col)
    avg_inv_h = f"AVERAGE('P&L BS'!{pc}121+'P&L BS'!{pc}122,'P&L BS'!{col}121+'P&L BS'!{col}122)"
    c = ws[f'{col}{arow}']
    c.value = f'={col}17/({avg_inv_h})'
    c.number_format = PCT_FMT
    c.font = GREY_ITALIC
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.0036
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1,
        value='Note: (b)/(c)/(e) defaults = FY23A-FY26A average ratio to average Policyholders’+Linked investments; (d) is unrealised mark-to-market on mostly-linked assets and is inherently unforecastable directionally - the small negative default is the same 4-year historical average, not a market call. All four are editable inputs.').font = Font(italic=True, size=9)
arow += 1

ws.cell(row=arow, column=1, value="Policyholders' Surplus margin (% of Total Income) - target for the liability-change plug")
margin_row = arow
for col in FCOLS:
    c = ws[f'{col}{arow}']
    c.value = 0.0268
    c.number_format = PCT_FMT
    c.fill = INPUT_FILL
arow += 1
ws.cell(row=arow, column=1,
        value="Note: investment gains/losses on policyholder funds mostly flow back into policyholder reserves (participating/linked business), not shareholder-distributable surplus - so row 45 'Fund Reserve for Linked Policies' is solved as the balancing item that holds Policyholders' Surplus at the target margin above (FY22A-FY26A average = 2.68%), rather than forecast independently. This keeps Surplus in the same thin, stable band the actuals show even though (b)-(e) above now move with the investment book.").font = Font(italic=True, size=9)
arow += 1

ws.cell(row=arow, column=1, value='Note: ratios (commission/premium, opex/premium, benefits/premium, GST/premium, expense ratios) held flat at FY26A').font = Font(italic=True, size=9)
arow += 1
ws.cell(row=arow, column=1, value='Note: Policy Liabilities & Provision for Linked Liabilities grown at the Premium growth rate; Investments grown in step with the liabilities/funds they back').font = Font(italic=True, size=9)


def prev_col(col):
    return get_column_letter(openpyxl.utils.column_index_from_string(col) - 1)


def set_formula(row, formula_by_col):
    for col, f in formula_by_col.items():
        c = ws[f'{col}{row}']
        c.value = f
        c.number_format = NUM_FMT


# ---- Revenue Account ----
# Row 7: (a) Premium = prior * (1+growth)
for col in FCOLS:
    pc = prev_col(col)
    ws[f'{col}7'] = f'={pc}7*(1+{col}${prem_growth_row})'
    ws[f'{col}7'].number_format = NUM_FMT

# Row 8: Reinsurance ceded = held at FY26A ratio to premium
ws['G8'] = f'=F8/F7*G7'
for col, pc in zip(FCOLS[1:], FCOLS[:-1]):
    ws[f'{col}8'] = f'=$F$8/$F$7*{col}7'
for col in FCOLS:
    ws[f'{col}8'].number_format = NUM_FMT
# Row 9: reinsurance accepted -> 0
for col in FCOLS:
    ws[f'{col}9'] = 0
    ws[f'{col}9'].number_format = NUM_FMT
# Row 10: Net premium sub-total
for col in FCOLS:
    ws[f'{col}10'] = f'=SUM({col}7:{col}9)'
    ws[f'{col}10'].number_format = NUM_FMT
    ws[f'{col}10'].font = BOLD

# Investment income rows 13-17.
# (a) Interest/Dividend - Gross: grows with the book (investment income growth assumption).
# (b)/(c)/(e): each held at its own historical average ratio to average Policyholders'+Linked
# investments (rows 121+122, which are themselves forecast further below in this script).
# (d) Revaluation/fair value change: same treatment as (b)/(c)/(e) rather than zeroed - see the
# assumptions-block note on why a historical-average ratio is used instead of a market call.
for col in FCOLS:
    pc = prev_col(col)
    ws[f'{col}13'] = f'={pc}13*(1+{col}${inv_growth_row})'
    ws[f'{col}13'].number_format = NUM_FMT
    avg_inv = f"AVERAGE('P&L BS'!{pc}121+'P&L BS'!{pc}122,'P&L BS'!{col}121+'P&L BS'!{col}122)"
    ws[f'{col}14'] = f'={avg_inv}*{col}${profit_sale_row}'
    ws[f'{col}15'] = f'={avg_inv}*{col}${loss_sale_row}'
    ws[f'{col}16'] = f'={avg_inv}*{col}${reval_row}'
    ws[f'{col}17'] = f'={avg_inv}*{col}${amort_row}'
    for r in (14, 15, 16, 17):
        ws[f'{col}{r}'].number_format = NUM_FMT

# Other income (20-22): hold flat at FY26A
for r in (20, 21, 22):
    for col in FCOLS:
        ws[f'{col}{r}'] = f'=$F${r}'
        ws[f'{col}{r}'].number_format = NUM_FMT

# Contribution from Shareholders (25-26): FY26A row26 has a genuine source-data gap (not
# disclosed for FY25/FY26), so holding it flat via "=$F$26" would silently reference a blank
# cell and evaluate to 0. Set both to 0 explicitly for the forecast (simplification - this line
# is inherently a volatile plug in the actuals, not a stable ratio to project).
for r in (25, 26):
    for col in FCOLS:
        ws[f'{col}{r}'] = 0
        ws[f'{col}{r}'].number_format = NUM_FMT

# Total Income (A), row 28
for col in FCOLS:
    ws[f'{col}28'] = f'={col}10+SUM({col}13:{col}17)+SUM({col}20:{col}22)+SUM({col}25:{col}26)'
    ws[f'{col}28'].number_format = NUM_FMT
    ws[f'{col}28'].font = BOLD

# Commission (31), Opex (32): ratio to premium held flat at FY26A
for r in (31, 32):
    for col in FCOLS:
        ws[f'{col}{r}'] = f'=$F${r}/$F$7*{col}7'
        ws[f'{col}{r}'].number_format = NUM_FMT

# Provisions/bad debts (33,34,35): hold flat at FY26A
for r in (33, 34, 35):
    for col in FCOLS:
        ws[f'{col}{r}'] = f'=$F${r}'
        ws[f'{col}{r}'].number_format = NUM_FMT

# GST (36): ratio to premium held flat
for col in FCOLS:
    ws[f'{col}36'] = f'=$F$36/$F$7*{col}7'
    ws[f'{col}36'].number_format = NUM_FMT

# Total Expenses (B), row 37
for col in FCOLS:
    ws[f'{col}37'] = f'=SUM({col}31:{col}36)'
    ws[f'{col}37'].number_format = NUM_FMT
    ws[f'{col}37'].font = BOLD

# Benefits paid (40), Interim bonus (41): ratio to premium held flat
for r in (40, 41):
    for col in FCOLS:
        ws[f'{col}{r}'] = f'=$F${r}/$F$7*{col}7'
        ws[f'{col}{r}'].number_format = NUM_FMT

# Change in liability (42-46): 42/43/44/46 held at a flat ratio-to-premium (same convention as
# benefits paid). Row 45 "Fund Reserve for Linked Policies" is instead SOLVED as the balancing
# item that holds Policyholders' Surplus (row 49) at the target margin set in the assumptions
# block - see the note there for why (investment performance on policyholder funds mostly flows
# back into reserves, not distributable surplus, so once (b)-(e) above are forecast from the
# investment book rather than zeroed, the liability build has to absorb that swing for Surplus to
# stay in a realistic band, rather than being forecast independently off premium).
for r in (42, 43, 44, 46):
    for col in FCOLS:
        ws[f'{col}{r}'] = f'=$F${r}/$F$7*{col}7'
        ws[f'{col}{r}'].number_format = NUM_FMT
for col in FCOLS:
    ws[f'{col}45'] = f'=({col}28*(1-{col}${margin_row})-{col}37)-({col}40+{col}41+{col}42+{col}43+{col}44+{col}46)'
    ws[f'{col}45'].number_format = NUM_FMT

# Total (C), row 47
for col in FCOLS:
    ws[f'{col}47'] = f'=SUM({col}40:{col}46)'
    ws[f'{col}47'].number_format = NUM_FMT
    ws[f'{col}47'].font = BOLD

# Surplus before tax (49)
for col in FCOLS:
    ws[f'{col}49'] = f'={col}28-{col}37-{col}47'
    ws[f'{col}49'].number_format = NUM_FMT
    ws[f'{col}49'].font = BOLD

# Tax (50,51): current tax held at FY26A effective rate on surplus; deferred = 0
for col in FCOLS:
    ws[f'{col}50'] = f'=$F$50/$F$49*{col}49'
    ws[f'{col}50'].number_format = NUM_FMT
    ws[f'{col}51'] = 0
    ws[f'{col}51'].number_format = NUM_FMT

# Surplus after tax (52)
for col in FCOLS:
    ws[f'{col}52'] = f'={col}49+{col}50+{col}51'
    ws[f'{col}52'].number_format = NUM_FMT
    ws[f'{col}52'].font = BOLD

# Appropriations (55-57): Transfer to SH grown at the premium growth rate (the FY26A
# transfer/surplus ratio is >100% due to lumpy FFA releases and is not a stable ratio to hold flat);
# balance goes to Funds for Future Appropriations.
for col in FCOLS:
    pc = prev_col(col)
    ws[f'{col}55'] = f'={pc}55*(1+{col}${prem_growth_row})'
    ws[f'{col}55'].number_format = NUM_FMT
    ws[f'{col}56'] = 0
    ws[f'{col}56'].number_format = NUM_FMT
    ws[f'{col}57'] = f'={col}52-{col}55-{col}56'
    ws[f'{col}57'].number_format = NUM_FMT

# ---- Shareholders' P&L ----
for col in FCOLS:
    ws[f'{col}62'] = f'={col}55'
    ws[f'{col}62'].number_format = NUM_FMT
    pc = prev_col(col)
    ws[f'{col}64'] = f'={pc}64*(1+{col}${inv_growth_row})'
    ws[f'{col}64'].number_format = NUM_FMT
    for r in (65, 66, 67):
        ws[f'{col}{r}'] = 0
        ws[f'{col}{r}'].number_format = NUM_FMT
    ws[f'{col}68'] = f'=$F$68'
    ws[f'{col}68'].number_format = NUM_FMT
    ws[f'{col}69'] = f'={col}62+{col}64+{col}68'
    ws[f'{col}69'].number_format = NUM_FMT
    ws[f'{col}69'].font = BOLD

for col in FCOLS:
    ws[f'{col}72'] = f'=$F$72'
    ws[f'{col}73'] = f'=$F$73'
    ws[f'{col}74'] = f'=$F$74'
    ws[f'{col}75'] = f'=$F$75'
    pc76 = prev_col(col)
    ws[f'{col}76'] = f'={pc76}76*(1+{col}${inv_growth_row})'  # grows from its real FY26A actual (9,813.7mn), not the row-26 gap
    ws[f'{col}77'] = f'=$F$77'
    ws[f'{col}78'] = f'=$F$78'
    for r in (72, 73, 74, 75, 76, 77, 78):
        ws[f'{col}{r}'].number_format = NUM_FMT
    ws[f'{col}79'] = f'=SUM({col}72:{col}78)'
    ws[f'{col}79'].number_format = NUM_FMT
    ws[f'{col}79'].font = BOLD

for col in FCOLS:
    ws[f'{col}81'] = f'={col}69-{col}79'
    ws[f'{col}81'].number_format = NUM_FMT
    ws[f'{col}81'].font = BOLD
    ws[f'{col}82'] = f'=$F$82/$F$81*{col}81'
    ws[f'{col}82'].number_format = NUM_FMT
    ws[f'{col}83'] = 0
    ws[f'{col}83'].number_format = NUM_FMT
    ws[f'{col}84'] = f'={col}81+{col}82+{col}83'
    ws[f'{col}84'].number_format = NUM_FMT
    ws[f'{col}84'].font = BOLD

for col in FCOLS:
    pc = prev_col(col)
    ws[f'{col}87'] = f'={pc}91'
    ws[f'{col}88'] = 0
    ws[f'{col}89'] = f'={col}84*{col}${payout_row}'
    ws[f'{col}90'] = 0
    for r in (87, 88, 89, 90):
        ws[f'{col}{r}'].number_format = NUM_FMT
    ws[f'{col}91'] = f'={col}87+{col}84-{col}89-{col}90'
    ws[f'{col}91'].number_format = NUM_FMT
    ws[f'{col}91'].font = BOLD

# ---- Balance Sheet ----
for col in FCOLS:
    pc = prev_col(col)
    ws[f'{col}97'] = f'={pc}97'  # share capital unchanged (no fresh issuance modelled)
    ws[f'{col}98'] = f'={pc}98'
    ws[f'{col}99'] = f'={pc}99+{col}84-{col}89-{col}90'  # reserves roll fwd with retained profit
    ws[f'{col}100'] = f'={pc}100'  # FVCA held flat (no MTM forecast)
    for r in (97, 98, 99, 100):
        ws[f'{col}{r}'].number_format = NUM_FMT
    ws[f'{col}101'] = f'=SUM({col}97:{col}100)'
    ws[f'{col}101'].number_format = NUM_FMT
    ws[f'{col}101'].font = BOLD

    ws[f'{col}104'] = f'={pc}104'  # borrowings held flat

    ws[f'{col}107'] = f'={pc}107'  # PH FVCA held flat
    ws[f'{col}108'] = f'={pc}108*(1+{col}${prem_growth_row})'  # policy liabilities grow with premium
    ws[f'{col}109'] = f'={pc}109*(1+{col}${prem_growth_row})'  # linked provision grows with premium
    for r in (107, 108, 109):
        ws[f'{col}{r}'].number_format = NUM_FMT
    ws[f'{col}110'] = f'=SUM({col}107:{col}109)'
    ws[f'{col}110'].number_format = NUM_FMT
    ws[f'{col}110'].font = BOLD

    ws[f'{col}113'] = f'={pc}113'
    ws[f'{col}114'] = f'={pc}114'
    ws[f'{col}115'] = f'={pc}115+{col}57'
    ws[f'{col}116'] = f'={pc}116'
    for r in (113, 114, 115, 116):
        ws[f'{col}{r}'].number_format = NUM_FMT

    ws[f'{col}117'] = f'={col}101+{col}104+{col}110+SUM({col}113:{col}116)'
    ws[f'{col}117'].number_format = NUM_FMT
    ws[f'{col}117'].font = BOLD

    # Application of funds - investments grown with the funds/liabilities they back
    ws[f'{col}120'] = f'={pc}120*(1+{col}${prem_growth_row})'
    ws[f'{col}121'] = f'={col}108'
    ws[f'{col}122'] = f'={col}109'
    ws[f'{col}123'] = f'={pc}123*(1+{col}${prem_growth_row})'
    ws[f'{col}124'] = f'={pc}124'
    ws[f'{col}125'] = f'={pc}125'
    for r in (120, 121, 122, 123, 124, 125):
        ws[f'{col}{r}'].number_format = NUM_FMT

    ws[f'{col}128'] = f'={pc}128*(1+{col}${prem_growth_row})'
    ws[f'{col}129'] = f'={pc}129*(1+{col}${prem_growth_row})'
    ws[f'{col}130'] = f'=SUM({col}128:{col}129)'
    ws[f'{col}131'] = f'={pc}131*(1+{col}${prem_growth_row})'
    ws[f'{col}132'] = f'={pc}132'
    ws[f'{col}133'] = f'=SUM({col}131:{col}132)'
    ws[f'{col}134'] = f'={col}130-{col}133'
    for r in (128, 129, 130, 131, 132, 133, 134):
        ws[f'{col}{r}'].number_format = NUM_FMT

    ws[f'{col}136'] = 0
    ws[f'{col}137'] = 0
    ws[f'{col}136'].number_format = NUM_FMT
    ws[f'{col}137'].number_format = NUM_FMT

    # Total assets = plug via the sum of application-of-funds items EXCEPT net current assets,
    # which is instead solved as the balancing item so the sheet ties by construction.
    ws[f'{col}134'] = f'={col}117-({col}120+{col}121+{col}122+{col}123+{col}124+{col}125+{col}136+{col}137)'
    ws[f'{col}134'].number_format = NUM_FMT
    ws[f'{col}134'].font = BOLD
    ws[f'{col}138'] = f'={col}120+{col}121+{col}122+{col}123+{col}124+{col}125+{col}134+{col}136+{col}137'
    ws[f'{col}138'].number_format = NUM_FMT
    ws[f'{col}138'].font = BOLD

# Check row (139), EPS/BVPS etc (141-144)
for col in FCOLS:
    ws[f'{col}139'] = f'={col}117-{col}138'
    ws[f'{col}139'].number_format = NUM_FMT
    ws[f'{col}141'] = f'={col}97/10'
    ws[f'{col}141'].number_format = NUM_FMT
    ws[f'{col}142'] = f'={col}84/{col}141'
    ws[f'{col}142'].number_format = '0.00'
    ws[f'{col}143'] = f'={col}101/{col}141'
    ws[f'{col}143'].number_format = '0.00'
    ws[f'{col}144'] = f'={col}110/{col}101'
    ws[f'{col}144'].number_format = '0.00'

for col in FCOLS:
    ws.column_dimensions[col].width = 14

wb.save(PATH)
print('Saved forecast columns to P&L BS.')
