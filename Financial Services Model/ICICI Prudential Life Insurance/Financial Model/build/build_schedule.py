import sys, os
sys.path.insert(0, os.path.dirname(__file__))
from common import CONSOL, YEARS, YEAR_LABELS, SEGMENTS, get_block, find_row, LAKH_TO_MN
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Schedule'

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
SECTION_FILL = PatternFill('solid', fgColor='D9E1F2')
BOLD = Font(bold=True)
WHITE_BOLD = Font(bold=True, color='FFFFFF')

ws['A2'] = "=+'P&L BS'!A2"
row = 4
# Column headers
ws.cell(row=row, column=1, value='Schedule (segment-wise, \u20b9 mn)')
for j, yl in enumerate(YEAR_LABELS):
    ws.cell(row=row, column=2 + j, value=yl)
for c in range(1, 2 + len(YEAR_LABELS)):
    ws.cell(row=row, column=c).font = WHITE_BOLD
    ws.cell(row=row, column=c).fill = HEADER_FILL
row += 2

NUM_FMT = '#,##0'


def write_section_header(title):
    global row
    ws.cell(row=row, column=1, value=title).font = BOLD
    ws.cell(row=row, column=1).fill = SECTION_FILL
    for c in range(2, 2 + len(YEAR_LABELS)):
        ws.cell(row=row, column=c).fill = SECTION_FILL
    row += 1


def write_segment_block(label, block_name, *label_substrings, scale=LAKH_TO_MN, bold_total=True):
    """Write 18 rows (one per segment) for the given metric, columns = years."""
    global row
    ws.cell(row=row, column=1, value=label).font = Font(italic=True)
    row += 1
    start_data_row = row
    for si, seg in enumerate(SEGMENTS):
        ws.cell(row=row, column=1, value='    ' + seg)
        is_total_row = seg in ('Par Total', 'NonPar Total', 'Linked Total', 'Grand Total')
        if is_total_row and bold_total:
            ws.cell(row=row, column=1).font = BOLD
        for j, fy in enumerate(YEARS):
            rows = get_block(fy, block_name)
            v = find_row(rows, *label_substrings)
            if v is not None and len(v) < 18:
                v = None
            val = v[si] * scale if v is not None else None
            c = ws.cell(row=row, column=2 + j, value=val)
            c.number_format = NUM_FMT
            if is_total_row and bold_total:
                c.font = BOLD
        row += 1
    row += 1
    return start_data_row


# ===================== Schedule 1: Premium =====================
write_section_header('Schedule 1: Premium')
write_segment_block('First year premiums', 'Premium', 'first year premium')
write_segment_block('Renewal premiums', 'Premium', 'renewal premium')
write_segment_block('Single premiums', 'Premium', 'single premium')
write_segment_block('Total Premium', 'Premium', 'total premium')

# ===================== Income from Investments =====================
write_section_header('Schedule 2: Income from Investments')
write_segment_block('(a) Interest, Dividends & Rent - Gross', 'RA', 'interest, dividends')
write_segment_block('(b) Profit on sale/redemption of investments', 'RA', 'profit on sale')
write_segment_block('(c) (Loss on sale/redemption of investments)', 'RA', 'loss on sale')
write_segment_block('(d) Transfer/Gain on revaluation/change in fair value', 'RA', 'transfer/gain on revaluation')
write_segment_block('(e) (Amortisation of Premium)/Discount on investments', 'RA', 'amortisation of premium')

# ===================== Other Income =====================
write_section_header('Other Income')
write_segment_block('(a) Income on unclaimed amount of policyholders', 'RA', 'income on unclaimed amount')
write_segment_block('(b) Fees and charges', 'RA', 'fees and charges')
write_segment_block('(c) Miscellaneous income', 'RA', 'miscellaneous income')

# ===================== Contribution from Shareholders A/c =====================
write_section_header("Contribution from Shareholders' A/c")
write_segment_block('(a) Towards Excess Expenses of Management', 'RA', 'towards excess expenses')
write_segment_block('(b) Towards deficit funding and others', 'RA', 'towards deficit funding')

# ===================== Commission =====================
write_section_header('Schedule 4: Commission')
write_segment_block('Gross Commission', 'Commission', 'gross commission')
write_segment_block('Net Commission', 'Commission', 'net commission')

# ===================== Operating Expenses =====================
write_section_header('Schedule 6: Operating Expenses related to Insurance Business')
write_segment_block('Operating Expenses related to Insurance Business (Total)', 'RA', 'operating expenses related to insurance business')

# ===================== Provisions =====================
write_section_header('Provisions')
write_segment_block('Provision for doubtful debts', 'RA', 'provision for doubtful debts')
write_segment_block('Bad debts written off', 'RA', 'bad debts written off')
write_segment_block('(a) For diminution in the value of investments (Net)', 'RA', 'for diminution in the value')

# ===================== GST =====================
write_section_header('Goods and Services Tax on ULIP Charges')
write_segment_block('GST on ULIP Charges', 'RA', 'goods and services tax on ulip')

# ===================== Benefits Paid =====================
write_section_header('Schedule 7: Benefits Paid')
write_segment_block('Benefits Paid (Gross)', 'RA', 'benefits paid (net) l-7', scale=1)  # placeholder overwritten below
# The RA page label is 'Benefits Paid (Net) L-7' representing NET benefits paid (already net of reinsurance) per RA presentation
write_segment_block('Benefits Paid (Net) [as per Revenue Account]', 'RA', 'benefits paid (net) l-7')
write_segment_block('Benefits Paid (Gross) [Schedule 7]', 'Benefits', 'benefits paid (gross)')
write_segment_block('Benefits paid (Net) [Schedule 7]', 'Benefits', 'benefits paid (net)')

write_segment_block('Interim Bonuses Paid', 'RA', 'interim bonuses paid')

# ===================== Change in valuation of liability =====================
write_section_header('Change in valuation of liability in respect of life policies')
write_segment_block('(a) Gross (Policy liabilities / mathematical reserves)', 'RA', '(a) gross**')
write_segment_block('(b) Amount ceded in Reinsurance', 'RA', 'amount ceded in reinsurance')
write_segment_block('(c) Amount accepted in Reinsurance', 'RA', 'amount accepted in reinsurance')
write_segment_block('(d) Fund Reserve for Linked Policies', 'RA', 'fund reserve for linked policies')
write_segment_block('(e) Fund for Discontinued Policies', 'RA', 'fund for discontinued policies')

# ===================== Surplus =====================
write_section_header('Surplus / (Deficit)')
write_segment_block('Surplus/(deficit) before tax', 'RA', 'surplus/(deficit) (d)')
write_segment_block('(a) Current tax credit/(charge)', 'RA', 'current tax credit')
write_segment_block('(b) Deferred tax credit/(charge)', 'RA', 'deferred tax credit')
write_segment_block('Surplus/(deficit) after tax', 'RA', 'surplus/(deficit) after tax')

# ===================== Appropriations =====================
write_section_header('Appropriations')
write_segment_block("Transfer to Shareholders' Account", 'RA', 'transfer to shareholders')
write_segment_block('Transfer to Other Reserves', 'RA', 'transfer to other reserves')
write_segment_block('Balance being Funds for Future Appropriations', 'RA', 'balance being funds for future')

# ===================== FFA walk =====================
write_section_header('Funds for Future Appropriation')
write_segment_block('Opening balance', 'RA', 'opening balance as at')
write_segment_block('Add: Current period appropriation', 'RA', 'add: current period appropriation')
write_segment_block('Balance carried forward to Balance Sheet', 'RA', 'balance carried forward to balance sheet')

# ===================== Total surplus detail =====================
write_section_header('Details of Total Surplus')
write_segment_block('(a) Interim & Terminal bonuses Paid', 'RA', 'interim & terminal bonuses paid')
write_segment_block('(b) Allocation of bonus to Policyholders', 'RA', 'allocation of bonus to policyholders')
write_segment_block('(c) Surplus shown in the Revenue Account', 'RA', 'surplus shown in the revenue account')

# Column widths
ws.column_dimensions['A'].width = 48
for j in range(len(YEAR_LABELS)):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14

ws.freeze_panes = 'B5'

out_path = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb.save(out_path)
print('Saved', out_path, 'rows used:', row)
