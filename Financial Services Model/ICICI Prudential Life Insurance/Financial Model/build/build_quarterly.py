# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

PATH = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\build\ICICI_Pru_Life_Model_new.xlsx'
wb = openpyxl.load_workbook(PATH)
while 'Quarterly' in wb.sheetnames:
    del wb['Quarterly']
ws = wb.create_sheet('Quarterly', 1)

HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
SECTION_FILL = PatternFill('solid', fgColor='D9E1F2')
BOLD = Font(bold=True)
WHITE_BOLD = Font(bold=True, color='FFFFFF')
NUM_FMT = '#,##0'
RATIO_FMT = '0.0%'
RS_FMT = '0.00'

Q_LABELS = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27']
L2M = 0.1   # Lakhs -> mn
CR2M = 10.0  # Crore -> mn

ws['A2'] = "=+'P&L BS'!A2"
row = 4


def header(title):
    global row
    ws.cell(row=row, column=1, value=title)
    for j, ql in enumerate(Q_LABELS):
        ws.cell(row=row, column=2 + j, value=ql)
    for c in range(1, 7):
        ws.cell(row=row, column=c).font = WHITE_BOLD
        ws.cell(row=row, column=c).fill = HEADER_FILL
    row += 2


def section(title):
    global row
    ws.cell(row=row, column=1, value=title).font = BOLD
    ws.cell(row=row, column=1).fill = SECTION_FILL
    for c in range(2, 7):
        ws.cell(row=row, column=c).fill = SECTION_FILL
    row += 1


def data_row(label, values, scale=L2M, bold=False, fmt=NUM_FMT, indent=0):
    global row
    ws.cell(row=row, column=1, value=('    ' * indent) + label)
    if bold:
        ws.cell(row=row, column=1).font = BOLD
    for j, v in enumerate(values):
        val = None if v is None else v * scale
        c = ws.cell(row=row, column=2 + j, value=val)
        c.number_format = fmt
        if bold:
            c.font = BOLD
    row += 1


# ================= POLICYHOLDERS' A/C (Rs Lakhs -> mn) =================
header("POLICYHOLDERS' ACCOUNT (\u20b9 mn, current-quarter standalone)")
section('Gross Premium Income')
data_row('(a) First Year Premium', [144542, 197517, 208113, 293051, 171186])
data_row('(b) Renewal Premium', [494165, 685178, 659389, 992824, 538360])
data_row('(c) Single Premium', [256697, 347008, 355100, 678880, 315517])
data_row('Net premium income (net of reinsurance)', [850319, 1184310, 1180926, 1918008, 974933], bold=True)
data_row('Income from investments (Net)', [1664859, -22667, 1074564, -1630241, 1850024])
data_row('Other income', [5242, 5792, 5766, 6187, 9360])
data_row("Transfer of funds from Shareholders' A/c", [11595, 34129, -31052, 84301, 5173])
data_row('Total', [2532015, 1201564, 2230204, 378255, 2839490], bold=True)
row += 1

section('Commission on')
data_row('(a) First Year Premium', [28020, 49423, 46491, 83919, 30423])
data_row('(b) Renewal Premium', [10330, 15624, 13107, 21006, 10364])
data_row('(c) Single Premium', [52588, 62225, 64153, 74622, 60629])
data_row('Net Commission (incl. rewards to agents/brokers)', [98492, 127272, 123751, 179547, 101416], bold=True)
row += 1

section('Operating Expenses related to Insurance Business')
data_row('(a) Employees remuneration and welfare expenses', [48970, 46594, 45949, 47024, 51171])
data_row('(b) Advertisement and publicity', [4714, 6075, 6391, 8242, 7358])
data_row('(c) Other operating expenses', [36972, 35259, 59273, 86568, 63011])
data_row('Expenses of Management (Commission + Opex)', [189148, 215200, 235364, 321381, 222956], bold=True)
data_row('Provisions for doubtful debts (incl. write-off)', [448, 2041, 2162, 1170, 641])
data_row('Provisions for/(reversal of) diminution in value of investments', [0, 0, 0, -1614, 0])
data_row('Goods and Services tax on ULIP charges', [16681, 15427, 730, 737, 845])
data_row('Current tax charge/(credit) [Policyholders]', [4676, 4682, 5490, -40144, 3845])
data_row('Benefits Paid (Net, incl. interim/other bonuses)', [976201, 1127665, 1240193, 1375448, 894777])
data_row('Change in actuarial liability', [1307239, -211943, 749390, -1441942, 1668814])
data_row('Total Expenses', [2494393, 1153072, 2233329, 215036, 2791878], bold=True)
row += 1
data_row('Surplus/(Deficit)', [37622, 48492, -3125, 163219, 47612], bold=True)
data_row('Transferred to Shareholders', [27060, 42032, -9689, 121116, 24504])
data_row('Funds for Future Appropriations (net movement)', [10562, 6460, 6564, 42103, 23108])
data_row('Total Surplus', [53858, 69797, 23344, 265538, 67549])
row += 2

# ================= SHAREHOLDERS' A/C =================
header("SHAREHOLDERS' ACCOUNT (\u20b9 mn, current-quarter standalone)")
data_row("Transfer from Policyholders' Account", [27060, 42032, -9689, 121116, 24504])
data_row('Investment Income', [24841, 31833, 27797, 42117, 26314])
data_row('Other income', [19, 22, 32, 26, 3106])
data_row('Total income under Shareholders\u2019 Account', [51920, 73887, 18140, 163259, 53924], bold=True)
data_row('Expenses other than those related to insurance business', [5329, 5057, 4473, 5034, 5629])
data_row("Transfer of funds to Policyholders A/c", [11595, 34129, -31052, 84301, 5173])
data_row('Provisions for doubtful debts (incl. write-off)', [0, 0, 0, 28, 0])
data_row('Provisions for diminution in value of investments', [513, 0, 0, 7125, 0])
data_row('Profit/(loss) before tax', [34483, 34701, 44719, 66771, 43122], bold=True)
data_row('Current tax charge/(credit)', [4275, 4775, 5699, 5890, 4504])
data_row('Profit/(loss) after tax (PAT)', [30208, 29926, 39020, 60881, 38618], bold=True)
data_row('Final Dividend per share (\u20b9, FV \u20b910)', [0, 0, 0, 1.65, 0], scale=1, fmt=RS_FMT)
row += 2

# ================= BALANCE SHEET =================
header('BALANCE SHEET (\u20b9 mn, at quarter-end)')
section('Sources of Funds')
data_row('Share capital', [144617, 144677, 144774, 144928, 145078])
data_row('Share application money', [5, 0, 0, 170, 23])
data_row('Reserve and surplus', [1077941, 1110939, 1163757, 1231120, 1251934])
data_row("Credit/(Debit) fair value change account (Shareholders')", [32726, 17109, 38426, -13103, 40486])
data_row("Shareholders' funds sub-total", [1255289, 1272725, 1346957, 1363115, 1437521], bold=True)
data_row('Borrowings', [260000, 260000, 259500, 259500, 259500])
data_row("FVCA (Policyholders')", [503840, 396349, 438268, 190219, 317616])
data_row('Revaluation reserve \u2013 investment property', [4422, 4422, 4422, 5347, 5347])
data_row('Policy liabilities (A)+(B)+(C)', [30164827, 29952884, 30702275, 29260333, 30929146])
data_row('  (A) Non-unit liabilities (mathematical reserves)', [13004942, 13395542, 13680719, 14155095, 14387657])
data_row('  (B) Provision for linked liabilities/fund reserves', [16560999, 15949012, 16410109, 14527436, 15922490])
data_row('  (C) Funds for discontinued policies', [598886, 608330, 611447, 577802, 618999])
data_row("Policyholders' funds sub-total", [30933089, 30613655, 31404465, 29715399, 31511609], bold=True)
data_row('Funds for Future Appropriations (Linked + Non-linked)', [138880, 145341, 151905, 194008, 217116])
data_row('Total (Sources of Funds)', [32327258, 32031721, 32903327, 31272522, 33166246], bold=True)
row += 1

section('Application of Funds')
data_row("Investments \u2013 Shareholders'", [1550910, 1583411, 1571073, 1572759, 1632197])
data_row("Investments \u2013 Policyholders'", [13236028, 13440521, 13931275, 14129952, 14583206])
data_row('Assets held to cover Linked Liabilities', [17159885, 16557342, 17021556, 15105238, 16541489])
data_row('Loans', [256652, 272662, 285279, 300623, 312549])
data_row('Fixed assets \u2013 net block', [83537, 83071, 73348, 71100, 72001])
data_row('Cash and Bank balances', [34318, 13719, 11016, 113770, 13758])
data_row('Advances and Other assets', [435448, 500867, 489824, 680051, 627086])
data_row('Current assets sub-total (A)', [469766, 514586, 500840, 793821, 640844])
data_row('Current liabilities', [424441, 416440, 475823, 696631, 611263])
data_row('Provisions', [5079, 3432, 4221, 4340, 4777])
data_row('Current liabilities & provisions sub-total (B)', [429520, 419872, 480044, 700971, 616040])
data_row('Net Current Assets (A-B)', [40246, 94714, 20796, 92850, 24804])
data_row('Total Assets (Application of Funds)', [32327258, 32031721, 32903327, 31272522, 33166246], bold=True)
data_row('Contingent liabilities', [111178, 106134, 96616, 82589, 82043])
row += 2

# ================= Analytical Ratios & KPIs (not Rs-mn) =================
header('Analytical Ratios & Key Performance Indicators')
data_row('Solvency Ratio (regulatory min. 150%)', [2.123, 2.132, 2.148, 2.273, 2.254], scale=1, fmt='0.0%')
data_row('Expenses of Management ratio (IRDAI statutory)', [0.211, 0.175, 0.193, 0.164, 0.218], scale=1, fmt=RATIO_FMT)
data_row("Policyholders' liabilities to Shareholders' fund", [24.546, 23.964, 23.235, 21.752, 21.891], scale=1, fmt='0.00"x"')

# PAT and No. of Shares shown as a memo right above EPS (build-up to EPS), pulled by formula
# from the rows already populated above rather than re-entered - single source of truth.
PAT_ROW = 53
SHARE_CAPITAL_ROW = 60
ws.cell(row=row, column=1, value='Profit After Tax (PAT, \u20b9 mn, memo)').font = Font(italic=True)
for j, col in enumerate(['B', 'C', 'D', 'E', 'F']):
    c = ws[f'{col}{row}']
    c.value = f'={col}{PAT_ROW}'
    c.number_format = NUM_FMT
    c.font = Font(italic=True)
row += 1
ws.cell(row=row, column=1, value='No. of Shares (mn) [Face Value \u20b910, memo]').font = Font(italic=True)
for j, col in enumerate(['B', 'C', 'D', 'E', 'F']):
    c = ws[f'{col}{row}']
    c.value = f'={col}{SHARE_CAPITAL_ROW}/10'
    c.number_format = NUM_FMT
    c.font = Font(italic=True)
row += 1

data_row('Basic EPS (\u20b9, not annualised)', [2.09, 2.07, 2.70, 4.20, 2.66], scale=1, fmt=RS_FMT)
data_row('Diluted EPS (\u20b9, not annualised)', [2.08, 2.06, 2.68, 4.18, 2.66], scale=1, fmt=RS_FMT)
row += 1

section('New Business (\u20b9 Cr as disclosed, converted to \u20b9 mn)')
data_row('Value of New Business (VNB), quarter-only', [457, 592, 615, 965, 571], scale=CR2M)
data_row('VNB margin, quarter-only', [0.245, 0.244, 0.244, 0.252, 0.267], scale=1, fmt=RATIO_FMT)
data_row('PAT, quarter-only (cross-check vs Shareholders A/c)', [302, 299, 390, 609, 386], scale=CR2M)
data_row('Annualised Premium Equivalent (APE)', [1864, 2421, 2525, 3830, 2136], scale=CR2M, bold=True)
data_row('  - Linked', [872, 1187, 1300, 1744, 928], scale=CR2M)
data_row('  - Non-linked (Savings)', [400, 535, 456, 794, 362], scale=CR2M)
data_row('  - Annuity', [100, 116, 153, 244, 133], scale=CR2M)
data_row('  - Group funds', [83, 165, 152, 435, 118], scale=CR2M)
data_row('  - Protection', [409, 419, 464, 613, 596], scale=CR2M)
data_row('      of which Retail Protection', [139, 170, 207, 276, 223], scale=CR2M)
row += 1

section('Persistency Ratios (12-month rolling, Regular/Limited premium basis)')
data_row('13th month', [0.860, 0.853, 0.844, 0.845, 0.840], scale=1, fmt=RATIO_FMT)
data_row('25th month', [0.834, 0.831, 0.828, 0.810, 0.770], scale=1, fmt=RATIO_FMT)
data_row('37th month', [0.751, 0.752, 0.755, 0.763, 0.773], scale=1, fmt=RATIO_FMT)
data_row('49th month', [0.698, 0.705, 0.713, 0.718, 0.717], scale=1, fmt=RATIO_FMT)
data_row('61st month', [0.638, 0.629, 0.618, 0.616, 0.619], scale=1, fmt=RATIO_FMT)
row += 1

section('Cost, Solvency, AUM & Other KPIs')
data_row('Cost/Total Premium, quarter-only', [0.212, 0.177, 0.194, 0.164, 0.218], scale=1, fmt=RATIO_FMT)
data_row('Cost/Savings-Premium, quarter-only', [0.141, 0.118, 0.126, 0.111, 0.136], scale=1, fmt=RATIO_FMT)
data_row('Net Worth (point-in-time, \u20b9 Cr->mn)', [12553, 12727, 13470, 13631, 14375], scale=CR2M)
data_row('AUM (point-in-time, \u20b9 Cr->mn)', [324489, 321494, 330729, 313634, 333818], scale=CR2M)
data_row('AUM Y-o-Y growth', [0.051, 0.003, 0.065, 0.014, 0.029], scale=1, fmt=RATIO_FMT)
data_row('New Business Sum Assured - Total, quarter-only (\u20b9 Cr->mn)', [371452, 305619, 338938, 434214, 489665], scale=CR2M)
data_row('New Business Sum Assured - Retail, quarter-only (\u20b9 Cr->mn)', [77750, 93864, 123995, 154164, 113413], scale=CR2M)
data_row('Total In-force Sum Assured (point-in-time, \u20b9 Cr->mn)', [4106000, 4216000, 4344000, 4611000, 4806000], scale=CR2M)
data_row('Claim Settlement Ratio, individual death claims', [0.996, 0.993, 0.993, 0.993, 0.993], scale=1, fmt=RATIO_FMT)
row += 2

header('Embedded Value (disclosed Q2 & Q4 only, PPT chart; \u20b9 Cr->mn)')
data_row('Embedded Value (EV)', [None, 50501, None, 52989, None], scale=CR2M)
data_row('EV Operating Profit (EVOP)', [None, None, None, 13325, None], scale=CR2M)
data_row('Return on Embedded Value (RoEV)', [None, None, None, 0.119, None], scale=1, fmt=RATIO_FMT)
data_row('Value of In-Force (VIF)', [None, 37761, None, 39664, None], scale=CR2M)

ws.column_dimensions['A'].width = 58
for j in range(5):
    ws.column_dimensions[get_column_letter(2 + j)].width = 14
ws.freeze_panes = 'B5'

wb.save(PATH)
print('Saved Quarterly tab. rows used:', row)
