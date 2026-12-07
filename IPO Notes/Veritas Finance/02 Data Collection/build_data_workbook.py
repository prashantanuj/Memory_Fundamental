import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = sys.argv[1]
wb = Workbook()
wb.remove(wb.active)

HDR = PatternFill('solid', fgColor='1F3864')
SEC = PatternFill('solid', fgColor='D9E1F2')
WHITE = Font(bold=True, color='FFFFFF')
BOLD = Font(bold=True)
BLUE = Font(color='0000FF')
BLUEB = Font(color='0000FF', bold=True)
ITAL = Font(italic=True, color='595959')
TOP = Border(top=Side(style='thin'))
NUM = '#,##0.0;(#,##0.0);-'
INT = '#,##0;(#,##0);-'
PCT = '0.00%;(0.00%);-'
X = '0.00"x"'
RS = '#,##0.00'

# chronological order used on every sheet
PER = ['FY24', 'FY25', 'FY26', 'H1FY26', 'H1FY27']
COL = ['B', 'C', 'D', 'E', 'F']


class Sheet:
    def __init__(self, name, title, unit, widths=(52, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13)):
        self.ws = wb.create_sheet(name)
        self.ws.sheet_view.showGridLines = False
        for i, w in enumerate(widths, 1):
            self.ws.column_dimensions[get_column_letter(i)].width = w
        self.ws['A1'] = title
        self.ws['A1'].font = Font(bold=True, size=13)
        self.ws['A2'] = unit
        self.ws['A2'].font = ITAL
        self.r = 4
        self.k = {}

    def head(self, label, cols=PER):
        for i, v in enumerate([label] + list(cols), 1):
            c = self.ws.cell(self.r, i, v)
            c.fill = HDR
            c.font = WHITE
            c.alignment = Alignment(horizontal='left' if i == 1 else 'center', wrap_text=True, vertical='center')
        self.r += 1

    def sec(self, label, n=6):
        for i in range(1, n + 1):
            self.ws.cell(self.r, i).fill = SEC
        self.ws.cell(self.r, 1, label).font = BOLD
        self.r += 1

    def row(self, label, vals, fmt=NUM, key=None, bold=False, scale=1.0):
        """vals: list in column order; numbers are inputs (blue), strings starting '=' are formulas."""
        c = self.ws.cell(self.r, 1, label)
        c.font = BOLD if bold else Font()
        for i, v in enumerate(vals, 2):
            if isinstance(v, (int, float)) and scale != 1.0:
                v = round(v * scale, 4)
            c = self.ws.cell(self.r, i, v)
            f = isinstance(v, str) and v.startswith('=')
            c.number_format = fmt
            if f:
                c.font = BOLD if bold else Font()
            else:
                c.font = BLUEB if bold else BLUE
            if bold:
                c.border = TOP
        if key:
            self.k[key] = self.r
        self.r += 1
        return self.r - 1

    def rhp(self, label, v, fmt=NUM, key=None, bold=False, scale=1.0):
        """v is in RHP order: H1FY27, H1FY26, FY26, FY25, FY24."""
        return self.row(label, v[::-1], fmt, key, bold, scale)

    def mn(self, label, v, key=None, bold=False):
        return self.rhp(label, v, NUM, key, bold, 0.1)

    def pc(self, label, v, key=None):
        return self.rhp(label, [None if x is None else x / 100 for x in v], PCT, key)

    def f(self, label, tmpl, fmt=NUM, key=None, bold=False, cols=COL):
        """tmpl uses {c} for column and {key} for row numbers."""
        return self.row(label, ['=' + tmpl.format(c=c, **self.k) for c in cols], fmt, key, bold)

    def note(self, text):
        self.ws.cell(self.r, 1, text).font = ITAL
        self.r += 1

    def gap(self):
        self.r += 1


UNIT = 'Rs crore (RHP figures are in Rs million, divided by 10). Blue = taken from RHP; black = formula. H1 = six months to 30-Sep.'

# ---------------------------------------------------------------- P&L
pl = Sheet('PL', 'Veritas Finance - Restated Statement of Profit and Loss', UNIT)
pl.head('Particulars')
pl.sec('Income')
pl.mn('Interest on loans', [10240.11, 8159.32, 17109.22, 14399.92, 10293.31], 'il')
pl.mn('Interest on bank deposits', [267.52, 198.76, 413.74, 323.85, 269.71], 'id')
pl.mn('Interest on government securities', [21.55, 18.66, 40.75, 2.83, 0], 'ig')
pl.mn('Interest on security deposits', [7.44, 10.10, 20.16, 18.01, 7.62], 'is')
pl.f('Interest income', 'SUM({c}{il}:{c}{is})', key='ii', bold=True)
pl.mn('Fee and commission income', [230.18, 179.28, 393.46, 348.34, 318.63], 'fee')
pl.mn('Net gain on fair value changes', [170.22, 119.22, 229.09, 250.84, 222.05], 'fv')
pl.mn('Net gain on derecognition (direct assignment)', [0, 0, 230.30, 158.79, 0], 'dg')
pl.mn('Sale of services', [2.28, 2.65, 5.39, 4.21, 0.71], 'sv')
pl.f('Revenue from operations', '{c}{ii}+SUM({c}{fee}:{c}{sv})', key='rev', bold=True)
pl.mn('Other income', [9.31, 19.05, 43.93, 67.21, 62.90], 'oi')
pl.f('Total income', '{c}{rev}+{c}{oi}', key='ti', bold=True)
pl.sec('Expenses')
pl.mn('Interest - bank term loans', [2384.13, 1855.42, 3913.83, 3389.27, 2549.64], 'f1')
pl.mn('Interest - cash credit / overdraft', [0, 0.07, 0.08, 0.29, 0.43], 'f2')
pl.mn('Interest - term loans from others', [300.64, 199.84, 354.25, 155.06, 167.08], 'f3')
pl.mn('Interest - securitisation', [383.46, 411.54, 798.41, 772.70, 141.63], 'f4')
pl.mn('Interest - debt securities', [448.26, 303.39, 707.27, 480.84, 253.53], 'f5')
pl.mn('Interest - lease liabilities', [16.28, 14.39, 27.57, 32.76, 31.85], 'f6')
pl.f('Finance costs', 'SUM({c}{f1}:{c}{f6})', key='fc', bold=True)
pl.mn('Fees and commission expense', [21.06, 12.56, 29.77, 23.05, 43.52], 'fx')
pl.mn('Employee benefits expense', [3048.12, 2390.75, 4929.79, 4071.10, 2916.10], 'emp')
pl.mn('  of which share based payment', [28.16, 100.17, 157.92, 193.31, 77.31])
pl.mn('Depreciation and amortisation', [149.93, 150.32, 302.23, 288.94, 235.63], 'dep')
pl.mn('Other expenses', [625.28, 468.32, 981.31, 763.33, 704.22], 'ox')
pl.mn('  of which legal and professional', [243.18, 147.61, 327.56, 184.26, 142.91])
pl.mn('  of which IT expenses', [102.38, 69.77, 154.48, 117.24, 76.66])
pl.sec('Impairment (credit cost)')
pl.mn('ECL charge on loans', [308.95, 429.96, 400.97, 715.24, 311.23], 'e1')
pl.mn('ECL on receivables / other financial assets', [0.12, -0.25, 1.12, -0.09, 0.85], 'e2')
pl.mn('ECL on undrawn commitments', [2.61, -2.67, -0.20, 5.28, 0], 'e3')
pl.mn('Loans written off', [616.98, 814.14, 1762.66, 1082.19, 652.25], 'wo')
pl.mn('Recovery on loans written off', [-149.03, -41.07, -83.85, -89.20, -62.67], 'rec')
pl.f('Impairment on financial instruments', 'SUM({c}{e1}:{c}{rec})', key='imp', bold=True)
pl.f('Total expenses', '{c}{fc}+{c}{fx}+{c}{emp}+{c}{dep}+{c}{ox}+{c}{imp}', key='tx', bold=True)
pl.gap()
pl.f('Net total income (total income - finance cost - fee expense)', '{c}{ti}-{c}{fc}-{c}{fx}', key='nti')
pl.f('Operating expenses (employee + depreciation + other)', '{c}{emp}+{c}{dep}+{c}{ox}', key='opx')
pl.f('Pre-provision operating profit', '{c}{nti}-{c}{opx}', key='ppop', bold=True)
pl.f('Profit before tax', '{c}{ti}-{c}{tx}', key='pbt', bold=True)
pl.mn('Current tax', [845.96, 592.00, 1249.73, 1149.12, 883.40], 'ct')
pl.mn('Deferred tax', [-145.95, -184.72, -192.85, -217.00, -104.28], 'dt')
pl.f('Profit after tax', '{c}{pbt}-{c}{ct}-{c}{dt}', key='pat', bold=True)
pl.f('Effective tax rate', '({c}{ct}+{c}{dt})/{c}{pbt}', PCT)
pl.mn('Other comprehensive income', [-21.67, -13.48, -24.84, -29.20, 4.37], 'oci')
pl.rhp('EPS basic (Rs; H1 not annualised)', [15.93, 9.85, 25.17, 22.44, 19.04], RS)
pl.rhp('EPS diluted (Rs; H1 not annualised)', [15.85, 9.77, 24.99, 22.25, 18.86], RS, 'epsd')
pl.note('Source: RHP summary statements (p.73) and notes 23-33 (pp.370-372). FY26 employee cost includes a Rs 8.9 cr Labour Codes charge.')

# ---------------------------------------------------------------- BS
bs = Sheet('BS', 'Veritas Finance - Restated Balance Sheet', UNIT)
bs.head('As at period end')
bs.sec('Assets')
bs.mn('Cash and cash equivalents', [9526.26, 8909.51, 8193.03, 5382.19, 4774.49], 'a1')
bs.mn('Other bank balances', [7152.27, 2430.95, 4814.09, 4194.09, 1819.70], 'a2')
bs.mn('Derivative financial instruments', [0, 0, 124.99, 0, 0], 'a3')
bs.mn('Receivables', [162.01, 3.60, 8.11, 3.81, 17.01], 'a4')
bs.mn('Loans (net of ECL)', [103152.44, 76968.44, 89334.25, 71878.78, 56345.49], 'loans')
bs.mn('Investments', [2042.54, 1305.78, 1602.72, 1706.95, 0], 'inv')
bs.mn('Other financial assets', [575.72, 487.25, 667.32, 575.83, 235.77], 'a7')
bs.f('Total financial assets', 'SUM({c}{a1}:{c}{a7})', key='tfa', bold=True)
bs.mn('Current tax assets', [0, 89.55, 36.19, 25.18, 15.88], 'n1')
bs.mn('Deferred tax assets', [995.40, 830.20, 842.16, 640.95, 414.13], 'n2')
bs.mn('Property, plant and equipment (incl. ROU)', [480.32, 388.81, 359.15, 429.87, 462.27], 'n3')
bs.mn('Intangibles under development', [11.42, 13.10, 3.41, 16.37, 4.91], 'n4')
bs.mn('Other intangible assets', [43.34, 66.37, 57.82, 73.14, 83.97], 'n5')
bs.mn('Other non-financial assets', [121.61, 288.55, 293.26, 229.11, 42.31], 'n6')
bs.f('Total assets', '{c}{tfa}+SUM({c}{n1}:{c}{n6})', key='ta', bold=True)
bs.sec('Liabilities')
bs.mn('Trade payables', [230.34, 138.35, 140.39, 61.85, 87.99], 'l1')
bs.mn('Debt securities', [12339.12, 7674.63, 9558.53, 5683.09, 3081.22], 'ds')
bs.mn('Borrowings (other than debt securities)', [76750.57, 53675.02, 64182.44, 50609.33, 36876.85], 'bor')
bs.mn('Other financial liabilities (incl. lease)', [1076.34, 779.55, 832.09, 762.50, 728.91], 'l4')
bs.mn('Current tax liabilities', [0.73, 0, 0, 0, 0], 'l5')
bs.mn('Provisions', [406.64, 234.15, 261.43, 133.76, 86.61], 'l6')
bs.mn('Other non-financial liabilities', [92.51, 68.92, 92.84, 73.99, 58.81], 'l7')
bs.f('Total liabilities', 'SUM({c}{l1}:{c}{l7})', key='tl', bold=True)
bs.sec('Equity')
bs.mn('Equity share capital', [1313.64, 1313.64, 1313.64, 1313.64, 1275.19], 'sc')
bs.mn('Other equity', [32053.44, 27897.85, 29955.14, 26518.11, 22020.35], 'oe')
bs.f('Total equity', '{c}{sc}+{c}{oe}', key='eq', bold=True)
bs.f('Total liabilities and equity', '{c}{tl}+{c}{eq}', key='tle', bold=True)
bs.f('Check: assets - liabilities and equity', 'ROUND({c}{ta}-{c}{tle},1)', key='chk')
bs.gap()
bs.mn('Net worth (RHP definition)', [33367.08, 29211.49, 31276.62, 27831.75, 23295.54], 'nw')
bs.rhp('Net asset value per share (Rs)', [254.16, 222.51, 238.24, 212.00, 182.68], RS, 'nav')
bs.note('Source: RHP p.72. FY26 net worth differs from total equity by the cash-flow hedge reserve.')

# ---------------------------------------------------------------- Cash flow
cf = Sheet('CashFlow', 'Veritas Finance - Restated Cash Flow (summary)', UNIT)
cf.head('Particulars')
cf.mn('Profit before tax', [2791.82, 1700.33, 4360.83, 3883.24, 3229.64])
cf.mn('Net (increase) in loans', [-14503.47, -6186.66, -20273.20, -17958.89, -22500.32])
cf.mn('Net cash from operating activities', [-11747.15, -3873.35, -14397.15, -13323.91, -19388.37], 'cfo')
cf.mn('Net cash from investing activities', [-2368.00, 2446.81, 85.44, -3711.87, 1343.30], 'cfi')
cf.mn('Equity raised', [0, 0, 0, 1420.98, 4924.36])
cf.mn('Debt securities raised', [4360.20, 2250.00, 4250.00, 3784.28, 2350.00])
cf.mn('Debt securities repaid', [-1500.00, -250.00, -387.50, -1171.81, -1050.00])
cf.mn('Other borrowings raised', [25814.59, 13736.80, 36186.85, 31463.67, 26721.60])
cf.mn('Other borrowings repaid', [-13119.66, -10683.25, -22724.77, -17666.41, -12283.55])
cf.mn('Net cash from financing activities', [15448.38, 4953.86, 17122.55, 17643.48, 20437.02], 'cff')
cf.f('Net change in cash', '{c}{cfo}+{c}{cfi}+{c}{cff}', key='net', bold=True)
cf.mn('Opening cash', [8193.03, 5382.19, 5382.19, 4774.49, 2382.54], 'op')
cf.f('Closing cash', '{c}{op}+{c}{net}', key='cl', bold=True)
cf.f('Check: closing cash - balance sheet', "ROUND({c}{cl}-BS!{c}%d,1)" % bs.k['a1'], key='chk')
cf.note('Source: RHP pp.74-75.')

# ---------------------------------------------------------------- Ratios
rt = Sheet('Ratios', 'Veritas Finance - Key ratios as reported in the RHP', 'H1 yields, costs and margins are annualised; H1 returns marked "not annualised" are not.')
rt.head('Ratio')
rt.sec('Yield, cost, margin (on average AUM unless stated)')
rt.pc('Yield on average loans', [20.89, 21.54, 21.22, 22.08, 22.70], 'y')
rt.pc('Yield on interest-earning assets', [19.89, 20.48, 20.16, 21.16, 21.71])
rt.pc('Average cost of borrowings', [8.86, 9.57, 9.21, 9.94, 9.90])
rt.pc('Incremental cost of borrowings', [8.66, 8.94, 8.70, 9.53, 9.78])
rt.pc('Spread', [12.03, 11.97, 12.01, 12.14, 12.80])
rt.pc('Net interest margin', [13.72, 14.23, 14.06, 14.72, 15.83])
rt.pc('Yield on disbursements', [20.61, 20.90, 20.94, 22.04, 22.31])
rt.sec('Efficiency and returns')
rt.pc('Opex / average AUM', [7.88, 8.02, 7.78, 7.94, 8.67])
rt.pc('Cost to income', [35.26, 34.87, 33.92, 33.26, 35.18])
rt.pc('Credit cost / average AUM', [1.59, 3.17, 2.58, 2.63, 1.99])
rt.pc('Return on average AUM (H1 not annualised)', [2.13, 1.71, 4.10, 4.53, 5.40])
rt.pc('Return on average total assets (H1 not annualised)', [1.85, 1.48, 3.54, 3.94, 4.68])
rt.pc('Return on average net worth (H1 not annualised)', [6.48, 4.54, 11.25, 11.52, 12.27])
rt.sec('RHP averages (used as ratio denominators)')
rt.mn('Average AUM', [98047.42, 75755.30, 80619.78, 65216.11, 45351.29], 'aaum')
rt.mn('Average total assets', [113319.26, 87561.32, 93243.73, 74902.68, 52307.40], 'ata')
rt.mn('Average net worth', [32296.02, 28511.66, 29375.55, 25612.75, 19974.02], 'anw')
rt.mn('Average borrowings', [79361.53, 57903.10, 62682.14, 48261.04, 31436.79])
rt.mn('Average interest-earning assets', [105970.35, 81887.35, 87223.82, 69687.93, 48692.93])
rt.sec('Recomputed, annualised (H1 x 2)')
ann = {'B': 1, 'C': 1, 'D': 1, 'E': 2, 'F': 2}
rt.row('RoAA', ['=PL!%s%d*%d/%s%d' % (c, pl.k['pat'], ann[c], c, rt.k['ata']) for c in COL], PCT)
rt.row('RoE', ['=PL!%s%d*%d/%s%d' % (c, pl.k['pat'], ann[c], c, rt.k['anw']) for c in COL], PCT)
rt.row('Average assets / average net worth (x)', ['=%s%d/%s%d' % (c, rt.k['ata'], c, rt.k['anw']) for c in COL], X)
rt.note('Source: RHP Selected Statistical Information pp.288-290. Half-yearly averages use quarter-end balances.')

# ---------------------------------------------------------------- Loan book
lb = Sheet('LoanBook', 'Veritas Finance - Loan book, disbursements and product metrics', UNIT)
lb.head('AUM by business')
lb.mn('Rural business and home construction loans', [64756.66, 52822.58, 59067.72, 50977.11, 42892.64], 'r')
lb.mn('Affordable home loans', [23549.25, 16682.77, 19524.91, 14086.31, 8242.97], 'h')
lb.mn('Used commercial vehicle loans', [10895.57, 5397.03, 8246.77, 3254.88, 2.17], 'v')
lb.mn('Working capital loans (unsecured)', [6268.59, 4103.68, 4503.53, 5168.13, 6100.09], 'w')
lb.f('Total AUM', 'SUM({c}{r}:{c}{w})', key='aum', bold=True)
lb.row('YoY growth (RHP)', [0.6198, 0.2839, 0.2430, 0.2123, 0.3350], PCT)
for k, n in [('r', 'Rural'), ('h', 'Affordable home'), ('v', 'Used CV'), ('w', 'Unsecured WC')]:
    lb.f('Mix - ' + n, '{c}{%s}/{c}{aum}' % k, PCT)
lb.gap()
lb.head('Disbursements')
lb.mn('Rural business and home construction loans', [14818.75, 9517.67, 24633.27, 21466.65, 21946.78], 'dr')
lb.mn('Affordable home loans', [5919.79, 3692.20, 8477.33, 7892.88, 7500.68], 'dh')
lb.mn('Used commercial vehicle loans', [4645.19, 2847.32, 7002.88, 3505.84, 2.20], 'dv')
lb.mn('Working capital loans (unsecured)', [3946.60, 2276.28, 5681.85, 6465.88, 7574.64], 'dw')
lb.f('Total disbursements', 'SUM({c}{dr}:{c}{dw})', key='dis', bold=True)
lb.mn('  of which in-house sourced', [21175.51, 13663.99, 34198.38, 32381.61, 32413.33])
lb.mn('  of which DSA sourced', [8154.83, 4669.47, 11596.95, 6949.63, 4610.97], 'dsa')
lb.f('DSA share', '{c}{dsa}/{c}{dis}', PCT)
for title, fmt, data, pct in [
    ('Yield on disbursement', PCT, [[21.86, 21.81, 21.86, 22.96, 22.67], [15.76, 16.49, 16.29, 16.64, 16.76], [18.30, 18.71, 18.56, 19.06, 18.84], [26.65, 27.51, 27.35, 27.29, 27.04]], True),
    ('Average ticket size (Rs lakh)', RS, [[5.4, 5.2, 5.3, 5.1, 4.9], [13.9, 11.1, 11.6, 11.3, 11.4], [6.7, 5.4, 5.9, 4.6, 3.7], [2.1, 1.7, 1.8, 1.7, 1.8]], False),
    ('Loan-to-value on disbursement (%)', RS, [[39.18, 38.14, 38.75, 36.78, 36.40], [44.94, 41.10, 42.38, 40.47, 41.00], [78.71, 76.68, 77.53, 76.62, 79.83], [None] * 5], False),
    ('Tenure on disbursement (years)', RS, [[5.93, 5.97, 5.93, 5.68, 5.50], [10.29, 10.01, 10.06, 10.01, 10.50], [3.52, 3.42, 3.47, 3.33, 3.10], [2.07, 1.26, 1.60, 1.31, 1.50]], False)]:
    lb.gap()
    lb.head(title)
    for n, d in zip(['Rural', 'Affordable home', 'Used CV', 'Unsecured WC'], data):
        if pct:
            lb.pc(n, d)
        else:
            lb.rhp(n, d, fmt)
lb.gap()
lb.head('AUM by state')
first = lb.r
for n, d in [('Tamil Nadu', [44618.51, 34070.75, 38990.06, 31319.09, 23883.85]), ('Andhra Pradesh', [21346.88, 16000.52, 18603.38, 14180.01, 8986.82]),
             ('Telangana', [11957.57, 9075.05, 10331.17, 8362.63, 6164.26]), ('Karnataka', [13616.57, 7534.20, 10118.43, 6783.12, 4868.63]),
             ('West Bengal', [6011.49, 5023.69, 5398.23, 5381.01, 6020.77]), ('Madhya Pradesh', [4070.83, 3723.79, 4122.94, 3825.54, 3502.85]),
             ('Odisha', [1175.65, 1212.51, 1243.37, 1321.61, 1555.14]), ('Jharkhand', [1472.98, 1413.25, 1447.88, 1442.05, 1680.08]),
             ('Bihar', [645.84, 558.41, 628.39, 466.11, 202.26]), ('Chhattisgarh', [208.67, 127.05, 176.84, 90.61, 23.34]),
             ('Puducherry', [345.08, 266.84, 282.24, 314.65, 349.87])]:
    lb.mn(n, d)
lb.k['s1'], lb.k['s2'] = first, lb.r - 1
lb.f('Total', 'SUM({c}{s1}:{c}{s2})', key='stot', bold=True)
lb.f('Tamil Nadu share', '{c}{s1}/{c}{stot}', PCT)
lb.note('Source: RHP pp.292-296. Ticket size converted from Rs million to Rs lakh.')

# ---------------------------------------------------------------- Asset quality
aq = Sheet('AssetQuality', 'Veritas Finance - Asset quality', UNIT)
aq.head('Gross loans by stage')
aq.mn('Stage 1', [101394.11, 75051.43, 87715.78, 70648.74, 55380.78], 'g1')
aq.mn('Stage 2', [1611.72, 1629.56, 1363.15, 1216.91, 831.12], 'g2')
aq.mn('Stage 3', [2464.24, 2325.07, 2264.00, 1620.78, 1025.97], 'g3')
aq.f('Total gross loans (AUM)', 'SUM({c}{g1}:{c}{g3})', key='g', bold=True)
aq.head('ECL allowance by stage')
aq.mn('Stage 1', [851.39, 642.37, 767.13, 538.86, 232.97], 'p1')
aq.mn('Stage 2', [302.97, 328.69, 226.24, 249.93, 114.24], 'p2')
aq.mn('Stage 3', [1163.27, 1066.56, 1015.31, 818.86, 545.17], 'p3')
aq.f('Total ECL', 'SUM({c}{p1}:{c}{p3})', key='p', bold=True)
aq.head('Ratios')
aq.f('GNPA (Stage 3 %)', '{c}{g3}/{c}{g}', PCT)
aq.f('NNPA (net Stage 3 %)', '({c}{g3}-{c}{p3})/({c}{g}-{c}{p3})', PCT)
aq.f('Provision coverage (Stage 3)', '{c}{p3}/{c}{g3}', PCT)
aq.f('Stage 2 %', '{c}{g2}/{c}{g}', PCT)
aq.f('Stage 1 coverage', '{c}{p1}/{c}{g1}', PCT)
aq.f('Stage 2 coverage', '{c}{p2}/{c}{g2}', PCT)
aq.f('Total ECL / gross loans', '{c}{p}/{c}{g}', PCT)
aq.mn('Loans written off', [616.98, 814.14, 1762.66, 1082.19, 652.25])
aq.mn('Recovery on written-off loans', [149.03, 41.07, 83.85, 89.20, 62.67])
aq.pc('Write-off / average AUM (H1 annualised)', [1.26, 2.15, 2.19, 1.66, 1.44])
aq.pc('Collection efficiency', [96.22, 94.42, 95.00, 95.67, 96.93])
for title, data in [
    ('GNPA % by business', [[3.21, 3.24, 3.29, 2.49, 2.09], [1.08, 0.82, 0.99, 0.23, 0], [0.59, 0.27, 0.43, 0.01, 0], [1.10, 11.23, 2.06, 6.15, 2.10]]),
    ('Stage 2 % by business', [[1.83, 2.55, 1.88, 1.85, 1.64], [1.32, 0.81, 0.95, 0.22, 0.05], [0.65, 0.32, 0.30, 0.05, 0], [0.67, 3.25, 0.92, 4.69, 2.03]]),
    ('NNPA % by business', [[1.72, 2.01, 1.87, 1.41, 1.02], [0.66, 0.56, 0.66, 0.15, 0], [0.31, 0.14, 0.22, 0.01, 0], [0.18, 2.88, 0.35, 1.42, 0.81]]),
    ('30+ DPD % by business', [[5.04, 5.79, 5.17, 4.34, 3.47], [2.40, 1.63, 1.94, 0.45, 0.05], [1.23, 0.58, 0.73, 0.06, 0], [1.77, 14.48, 2.97, 10.84, 4.12]]),
    ('Collection efficiency by business', [[95.52, 94.76, 95.06, 96.22, 96.67], [98.07, 98.53, 98.51, 99.66, 99.97], [98.49, 99.24, 99.06, 99.72, None], [95.95, 90.52, 91.42, 93.22, 97.19]])]:
    aq.gap()
    aq.head(title)
    for n, d in zip(['Rural', 'Affordable home', 'Used CV', 'Unsecured WC'], data):
        aq.pc(n, d)
aq.gap()
aq.head('Delinquency buckets, total book')
aq.pc('1+ DPD', [4.89, 6.70, 4.74, 4.85, 3.61])
aq.pc('30+ DPD', [3.86, 5.01, 3.97, 3.86, 3.05])
aq.pc('60+ DPD', [2.65, 3.41, 2.72, 2.64, 2.02])
aq.pc('90+ DPD', [2.34, 2.94, 2.48, 2.21, 1.79])
aq.gap()
aq.head('Securitised pool (inside rural book)')
aq.mn('Securitised gross loans', [10611.93, 9931.93, 11140.83, 9773.98, 5735.84])
aq.pc('Securitised GNPA %', [3.11, 2.56, 2.84, 1.14, 0.22])
aq.note('Source: RHP pp.299-304.')

# ---------------------------------------------------------------- Borrowings & capital
bc = Sheet('Funding_Capital', 'Veritas Finance - Borrowings, liquidity, ALM and capital', UNIT)
bc.head('Borrowings by instrument')
bc.mn('Non-convertible debentures', [11378.47, 7674.63, 9558.53, 5683.09, 3081.22], 'b1')
bc.mn('Commercial paper', [960.65, 0, 0, 0, 0], 'b2')
bc.mn('Bank term loans - rupee', [59941.82, 42591.84, 47090.77, 38382.05, 30391.01], 'b3')
bc.mn('Bank term loans - foreign currency', [0, 0, 2855.84, 0, 0], 'b4')
bc.mn('Term loans from NBFCs / FIs', [6766.12, 3631.65, 5947.32, 4400.69, 1288.92], 'b5')
bc.mn('Securitisation', [10042.63, 7375.04, 8098.51, 7766.72, 5071.94], 'b6')
bc.mn('Loans repayable on demand', [0, 76.49, 190.00, 59.87, 124.98], 'b7')
bc.f('Total borrowings', 'SUM({c}{b1}:{c}{b7})', key='tb', bold=True)
bc.mn('Fixed-rate borrowings', [24110.18, 15923.75, 19757.16, 14578.62, 8416.90], 'fx')
bc.f('Floating-rate share', '1-{c}{fx}/{c}{tb}', PCT)
bc.mn('Fresh borrowings in period', [30008.78, 15750.00, 39810.00, 35247.95, 29071.60])
bc.mn('Undrawn sanctions', [4100.00, 5384.71, 4871.20, 3264.81, 1085.02])
bc.pc('Top 10 lenders share', [54.79, 62.31, 56.55, 62.72, 68.93])
bc.rhp('Average tenure at origination (months)', [54.92, 52.63, 55.21, 50.76, 49.81], RS)
bc.rhp('Average residual tenure (months)', [42.00, 38.38, 41.22, 38.01, 39.62], RS)
bc.rhp('Debt / equity (x)', [2.67, 2.10, 2.36, 2.02, 1.72], X)
bc.gap()
bc.head('Capital and liquidity')
bc.mn('Tier I capital', [28746.88, 25876.00, 27694.42, 25006.56, 21868.85], 't1')
bc.mn('Tier II capital', [0, 0, 0, 0, 0], 't2')
bc.mn('Risk weighted assets', [98717.50, 70429.49, 83436.95, 66124.04, 52706.00], 'rwa')
bc.f('CRAR (all Tier I)', '({c}{t1}+{c}{t2})/{c}{rwa}', PCT)
bc.row('RWA / total assets', ['=%s%d/BS!%s%d' % (c, bc.k['rwa'], c, bs.k['ta']) for c in COL], PCT)
bc.pc('Liquidity coverage ratio', [188.19, 176.14, 270.94, 148.95, 146.21])
bc.row('Credit rating (CARE, long term)', ['A+ Stable', 'A+ Positive', 'AA- Stable', 'AA- Stable', 'AA- Stable'], '@')
bc.gap()
bc.head('ALM at 30-Sep-2026', ['Liabilities*', 'Assets', 'Gap', 'Cumulative'])
for i, (n, l, a) in enumerate([('Up to 1 year', 29898.75, 40948.64), ('1 to 3 years', 45002.39, 38289.29), ('3 to 5 years', 15494.66, 25897.71), ('Over 5 years', 38258.51, 23400.78)]):
    r = bc.r
    prev = 'E%d+' % (r - 1) if i else ''
    bc.row(n, [l / 10, a / 10, '=C%d-B%d' % (r, r), '=%sD%d' % (prev, r)])
bc.note('*Includes equity. Source: RHP pp.291-292, 299.')

# ---------------------------------------------------------------- Operations
op = Sheet('Operations', 'Veritas Finance - Branches, people, customers', 'Counts; productivity in Rs crore.')
op.head('Particulars')
for n, d in [('States', [10, 10, 10, 10, 10]), ('Branches', [466, 440, 444, 438, 382]), ('Service centres', [41, 70, 67, 70, 52]),
             ('Employees', [9112, 8583, 8329, 7796, 6299]), ('Sales managers', [4525, 3893, 3801, 3415, 3160]),
             ('Collection managers', [1618, 1688, 1691, 1505, 883]), ('Active customers', [257771, 216314, 231752, 211389, 176082]),
             ('  Rural', [170381, 142128, 156534, 135857, 115430]), ('  Affordable home', [23214, 16881, 20057, 14133, 7869]),
             ('  Used CV', [21740, 11510, 16885, 6941, 6]), ('  Unsecured WC', [42436, 45795, 38276, 54458, 52777])]:
    op.rhp(n, d, INT)
op.pc('New-to-credit borrowers', [13.39, 16.14, 15.55, 19.61, 22.33])
op.pc('Self-employed borrowers', [89.38, 92.84, 90.78, 94.21, 95.42])
op.pc('Employee attrition (H1 annualised)', [57.73, 57.44, 62.07, 64.28, 58.50])
op.mn('AUM per branch', [226.33, 179.56, 205.73, 167.78, 149.84])
op.mn('AUM per sales manager', [23.31, 20.29, 24.03, 21.52, 18.11])
op.mn('Disbursement per branch (not annualised)', [62.94, 41.67, 103.14, 89.80, 96.92])
op.pc('Cash share of collections', [3.48, 6.60, 4.69, 10.18, 10.16])
op.note('Source: RHP pp.298, 303 and Our Business (employees).')

# ---------------------------------------------------------------- Issue & valuation
iv = Sheet('Issue_Valuation', 'Veritas Finance IPO - Terms and valuation at the price band', 'Rs crore unless stated. Blue = from price band ad / RHP; black = formula.', (58, 18, 18, 40))
iv.head('Offer terms', ['Floor', 'Cap'])
iv.row('Price (Rs)', [333, 351], RS, 'px')
iv.row('Fresh issue (Rs cr)', [900, 900], NUM, 'fresh')
iv.row('Fresh shares', [27027027, 25641025], INT, 'fsh')
iv.row('Offer for sale shares', [8078966, 8078966], INT, 'osh')
iv.f('Offer for sale (Rs cr)', '{c}{osh}*{c}{px}/1e7', key='ofs', cols=['B', 'C'])
iv.f('Total issue (Rs cr)', '{c}{fresh}+{c}{ofs}', key='tot', bold=True, cols=['B', 'C'])
iv.row('Post-issue shares (market cap basis, per ad)', [158311236, 156925234], INT, 'post')
iv.f('Pre-issue shares', '{c}{post}-{c}{fsh}', INT, 'pre', cols=['B', 'C'])
iv.f('Post-issue market cap', '{c}{post}*{c}{px}/1e7', key='mc', bold=True, cols=['B', 'C'])
iv.f('Issue as % of post-issue shares', '({c}{fsh}+{c}{osh})/{c}{post}', PCT, cols=['B', 'C'])
iv.gap()
iv.head('Valuation multiples', ['Floor', 'Cap'])
two = ['B', 'C']
iv.f('P/E - FY26 diluted EPS (as in ad, pre-money)', '{c}{px}/PL!$D$%d' % pl.k['epsd'], X, cols=two)
iv.f('P/E - FY26 PAT on post-issue market cap', '{c}{mc}/PL!$D$%d' % pl.k['pat'], X, cols=two)
iv.f('P/E - H1FY27 PAT annualised, post-money', '{c}{mc}/(PL!$F$%d*2)' % pl.k['pat'], X, cols=two)
iv.f('P/BV - Sep-26 net worth, pre-money', '{c}{px}/BS!$F$%d' % bs.k['nav'], X, cols=two)
iv.f('Post-money net worth at Sep-26 (before issue costs)', 'BS!$F$%d+{c}{fresh}' % bs.k['nw'], NUM, 'pnw', cols=two)
iv.f('Post-money BVPS (Rs)', '{c}{pnw}*1e7/{c}{post}', RS, 'bv', cols=two)
iv.f('P/BV - post-money', '{c}{px}/{c}{bv}', X, cols=two)
iv.f('Post-money adjusted BVPS, net of net Stage 3 (Rs)', '({c}{pnw}-(AssetQuality!$F$%d-AssetQuality!$F$%d))*1e7/{c}{post}' % (aq.k['g3'], aq.k['p3']), RS, 'abv', cols=two)
iv.f('P/ABV - post-money', '{c}{px}/{c}{abv}', X, cols=two)
iv.gap()
iv.head('Selling shareholders', ['Shares offered', 'Cost per share (Rs)'])
for n, s, c in [('Lok Capital Growth Fund', 4518057, 92.56), ('British International Investment plc', 2590000, 82.85), ('Growth Catalyst Partners LLC', 470909, 330.00), ('Vidya Arulmany', 500000, 10.00)]:
    r = iv.row(n, [s], INT)
    cc = iv.ws.cell(r, 3, c)
    cc.number_format, cc.font = RS, BLUE
iv.gap()
iv.head('Timetable and structure', ['Detail'])
for n, v in [('Anchor bidding', '8-Dec-2026'), ('Bid opens / closes', '9-Dec-2026 / 11-Dec-2026'), ('Basis of allotment (on or about)', '14-Dec-2026'),
             ('Listing', 'BSE and NSE; 16-Dec-2026 per press reports'), ('Lot size', '42 shares'), ('QIB portion', 'Not more than 50% of the offer'),
             ('Lead managers', 'ICICI Securities, IIFL Capital, JM Financial, SBI Capital'), ('Use of fresh issue', 'Augment capital base for onward lending'),
             ('Promoter', 'None identified (professionally managed)'), ('Pre-IPO placement', 'None'), ('Dividend', 'None in FY24-FY26 or H1FY27'),
             ('Last secondary trade by director-nominating holders', 'Rs 643.71 (9-Jul-2024); cap price is 0.55x that')]:
    iv.row(n, [v], '@')
iv.note('Sources: price band advertisement; RHP pp.1-3, 126-147, 287.')

# ---------------------------------------------------------------- Shareholding
sh = Sheet('Shareholding', 'Veritas Finance - Shareholding, fully diluted', 'Per price band ad; includes vested ESOPs. Post-issue shown at cap price Rs 351.', (44, 18, 12, 18, 12))
sh.head('Shareholder', ['Pre-issue shares', 'Pre %', 'Post shares (cap)', 'Post %'])
holders = [('Norwest Venture Partners X - Mauritius*', 28750308, 28750308), ('Kedaara Capital Fund II LLP', 20087374, 20087374),
           ('British International Investment plc', 13760568, 11170568), ('D. Arulmany (MD & CEO)', 12449491, 12449491),
           ('Lok Capital Growth Fund', 10757276, 6239219), ('Multiples Private Equity Fund III', 10295904, 10295904),
           ('Venus Investments Pvt Ltd', 10295904, 10295904), ('Avendus Future Leaders Fund II', 3865271, 3865271),
           ('Evolvence India Fund III Ltd', 3387371, 3387371), ('Sheela Pai Cole', 3364247, 3364247), ('Other public shareholders', 16308579, 49057661)]
s0 = sh.r
s1 = s0 + len(holders) - 1
for n, a, b in holders:
    r = sh.r
    sh.row(n, [a, '=B%d/$B$%d' % (r, s1 + 1), b, '=D%d/$D$%d' % (r, s1 + 1)], INT)
    sh.ws.cell(r, 3).number_format = sh.ws.cell(r, 5).number_format = PCT
r = sh.r
sh.row('Total', ['=SUM(B%d:B%d)' % (s0, s1), '=SUM(C%d:C%d)' % (s0, s1), '=SUM(D%d:D%d)' % (s0, s1), '=SUM(E%d:E%d)' % (s0, s1)], INT, bold=True)
sh.ws.cell(r, 3).number_format = sh.ws.cell(r, 5).number_format = PCT
sh_total = r
sh.note('*Norwest voting rights are capped at 4.99999% except on limited matters. Kedaara holds 15.07%.')

# ---------------------------------------------------------------- Peers
pr = Sheet('Peers', 'Listed peers as chosen in the RHP', 'Prices at 30-Nov-2026 close (RHP). Peer figures consolidated for valuation; Aptus KPIs are standalone.', (46, 15, 15, 15, 15, 15, 15))
pr.head('Valuation (FY26 basis)', ['Veritas (cap)', 'Five Star', 'SBFC', 'Aavas', 'Aptus', 'Sundaram Fin'])
def prow(label, vals, fmt=NUM, scale=1.0):
    return pr.row(label, vals, fmt, scale=scale)
prow('Price (Rs)', ['=Issue_Valuation!C%d' % iv.k['px'], 394.65, 85.01, 1104.10, 184.25, 4324.85], RS)
prow('Market cap (Rs cr)', ['=Issue_Valuation!C%d' % iv.k['mc'], 116490.92, 94056.27, 87536.08, 92261.85, 480507.53], NUM, 0.1)
p_eps = prow('EPS diluted FY26 (Rs)', ['=PL!D%d' % pl.k['epsd'], 37.25, 4.10, 82.14, 18.84, 186.81], RS)
p_nav = prow('NAV per share Mar-26 (Rs)', ['=BS!D%d' % bs.k['nav'], 250.03, 33.67, 637.07, 101.05, 1340.51], RS)
p_pe = prow('P/E (x)', ['=B5/B%d' % p_eps, 10.59, 20.73, 13.44, 9.78, 23.15], X)
p_pb = prow('P/B (x)', ['=B5/B%d' % p_nav, 1.58, 2.52, 1.73, 1.82, 3.23], X)
pr.row('Peer simple average P/E (computed)', ['=AVERAGE(C%d:G%d)' % (p_pe, p_pe)], X, bold=True)
pr.row('Peer simple average P/B (computed)', ['=AVERAGE(C%d:G%d)' % (p_pb, p_pb)], X, bold=True)
pr.note('RHP states peer average P/E 15.54x; the price band ad quotes 15.83x. Veritas P/E and P/B here are on pre-issue per-share figures.')
names = ['Veritas', 'Five Star', 'SBFC', 'Aavas', 'Aptus', 'Sundaram Fin']
for title, idx in [('Operating KPIs - FY26', 0), ('Operating KPIs - H1FY27 (returns not annualised)', 1)]:
    pr.gap()
    pr.head(title, names)
    data = [
        ('AUM (Rs cr)', [(91342.93, 105470.07), (132246, 146396), (112700, 125920), (234517.10, 248010.58), (93060, 100860), (798170, 872040)], NUM, 0.1),
        ('AUM growth YoY', [(24.30, 33.50), (11.35, 13.95), (28.84, 26.71), (14.85, 16.13), (17.60, 19.93), (15.84, 17.86)], PCT, 0.01),
        ('Branches', [(444, 466), (844, 875), (251, 257), (435, 443), (339, 397), (958, 1021)], INT, 1),
        ('Net worth (Rs cr)', [(31276.62, 33367.08), (73801.54, 79034.40), (37251.52, 40490.97), (50508.45, 53984.60), (42741.12, 45466.59), (148936.50, 160586.30)], NUM, 0.1),
        ('PAT (Rs cr)', [(3303.95, 2091.81), (10987.45, 5707.00), (4508.33, 2689.97), (6548.81, 3527.88), (6928.70, 3934.42), (20054.00, 11261.00)], NUM, 0.1),
        ('Yield on average AUM', [(21.22, 20.89), (23.91, 23.68), (15.39, 16.31), (9.98, 10.67), (15.50, 15.51), (10.50, 10.91)], PCT, 0.01),
        ('Cost of borrowings', [(9.21, 8.86), (9.02, 8.45), (8.54, 8.25), (None, None), (None, None), (None, None)], PCT, 0.01),
        ('NIM', [(14.06, 13.72), (18.13, 18.78), (10.01, 10.47), (4.95, 5.67), (10.27, 10.84), (4.13, 4.76)], PCT, 0.01),
        ('Opex / average AUM', [(7.78, 7.88), (6.55, 7.38), (4.17, 4.14), (3.31, 3.04), (2.45, 2.65), (2.46, 2.46)], PCT, 0.01),
        ('Credit cost / average AUM', [(2.58, 1.59), (1.71, 1.82), (1.26, 1.39), (0.16, 0.22), (0.56, 0.25), (0.74, 0.73)], PCT, 0.01),
        ('Return on average AUM', [(4.10, 2.13), (8.67, 4.12), (4.53, 2.26), (3.03, 1.47), (8.16, 4.05), (2.70, 1.35)], PCT, 0.01),
        ('Return on equity', [(11.25, 6.48), (16.09, 7.46), (13.09, 6.93), (13.96, 6.75), (17.32, 8.97), (None, 7.73)], PCT, 0.01),
        ('GNPA (Stage 3)', [(2.48, 2.34), (3.37, 3.48), (2.61, 2.64), (1.05, 1.11), (1.29, 1.68), (1.44, 1.84)], PCT, 0.01),
        ('Provision coverage', [(44.85, 47.21), (40.65, 38.51), (41.00, 41.67), (44.56, 36.94), (25.58, 24.40), (52.08, 50.54)], PCT, 0.01),
        ('CRAR', [(33.19, 29.12), (51.89, 48.69), (32.84, 31.27), (44.56, 43.77), (71.00, 69.20), (18.95, 18.52)], PCT, 0.01),
        ('Debt / equity (x)', [(2.36, 2.67), (1.11, 1.01), (1.92, 2.31), (3.09, 3.05), (1.21, 1.84), (4.08, 4.69)], X, 1)]
    for label, v, fmt, sc in data:
        prow(label, [None if p[idx] is None else p[idx] for p in v], fmt, sc)
pr.note('Aavas FY26 and FY25 provision coverage equals its CRAR (44.56% / 44.50%) in the RHP - looks like a drafting error.')

# ---------------------------------------------------------------- Industry & flags
nt = Sheet('Industry_Flags', 'Industry outlook (industry report in the RHP, Nov-2026) and points to examine', 'For use in the model and write-up.', (34, 120))
nt.head('Industry', ['Detail'])
for a, b in [('Systemic credit', 'Expected 13-15% CAGR FY26-FY29P, to Rs 325-340 trillion from Rs 223.8 trillion'),
             ('Secured MSME credit', 'Industry report projects 18-19% CAGR FY26-FY29P, Rs 15.4 trillion to Rs 25-26 trillion; FY24-26 CAGR 22.7%'),
             ('Commercial vehicle finance', 'Expected 11-13% CAGR FY26-FY29P, Rs 6.4 trillion to Rs 8.7-9.2 trillion')]:
    nt.row(a, [b], '@')
nt.gap()
nt.head('Points to examine', ['Observation from the data collected'])
for a, b in [
    ('Growth', 'AUM +33.5% YoY at Sep-26; disbursements +60% against a flat H1FY26 base'),
    ('Margin drift', 'Yield 22.70% (FY24) to 20.89% (H1FY27) as affordable home and used CV rise; cost of borrowing also down to 8.86%'),
    ('Operating cost', 'Opex 7.9% of average AUM, highest of the RHP peer set; employee attrition 58-64%'),
    ('Asset quality', 'H1FY27 credit cost 1.59% vs 3.17% in H1FY26, helped by Rs 14.9 cr recoveries; rural book GNPA 3.21% vs 2.09% in FY24'),
    ('Seasoning', 'Used CV and affordable home books are young; their low GNPA is not yet tested'),
    ('Returns', 'FY26 RoE 11.25% with CRAR 29%; the Rs 900 cr fresh issue lowers leverage further'),
    ('Concentration', 'Tamil Nadu 42% of AUM; the four southern states about 87%'),
    ('Sourcing', 'DSA share of disbursements up from 12% (FY24) to 28% (H1FY27)'),
    ('Derecognition income', 'FY26 Rs 23.0 cr and FY25 Rs 15.9 cr of assignment gain; none in H1FY27'),
    ('Valuation anchor', 'Cap price is below the Jul-2024 secondary price of Rs 643.71'),
    ('Audit remarks', 'FY25-FY26 audit reports carry audit-trail / books back-up modifications (risk factor 20)'),
    ('Not collected yet', 'Quarterly P&L, ESOP schedule, contingent liabilities, litigation detail, analyst presentation')]:
    nt.row(a, [b], '@')
for r in nt.ws.iter_rows(min_col=2, max_col=2):
    for c in r:
        c.alignment = Alignment(wrap_text=True, vertical='top')

# ---------------------------------------------------------------- Checks
ck = Sheet('Checks', 'Tie-out: workbook formulas against totals printed in the RHP', 'Difference in Rs crore (ratios in %-points). All should be zero within rounding.')
ck.head('Check (formula minus RHP figure)')
def check(label, sheet, row, printed, scale=0.1):
    """printed in RHP order."""
    v = printed[::-1]
    ck.row(label, ['=ROUND(%s!%s%d-%s,1)' % (sheet, c, row, round(x * scale, 4)) for c, x in zip(COL, v)], NUM)
check('Interest income', 'PL', pl.k['ii'], [10536.62, 8386.84, 17583.87, 14744.61, 10570.64])
check('Total income', 'PL', pl.k['ti'], [10948.61, 8707.04, 18486.04, 15574.00, 11174.93])
check('Finance costs', 'PL', pl.k['fc'], [3532.77, 2784.65, 5801.41, 4830.92, 3144.16])
check('Impairment', 'PL', pl.k['imp'], [779.63, 1200.11, 2080.70, 1713.42, 901.66])
check('Total expenses', 'PL', pl.k['tx'], [8156.79, 7006.71, 14125.21, 11690.76, 7945.29])
check('Profit after tax', 'PL', pl.k['pat'], [2091.81, 1293.05, 3303.95, 2951.12, 2450.52])
check('Total assets', 'BS', bs.k['ta'], [124263.33, 91782.11, 106336.50, 85156.27, 64215.93])
check('Total equity', 'BS', bs.k['eq'], [33367.08, 29211.49, 31268.78, 27831.75, 23295.54])
check('AUM by business', 'LoanBook', lb.k['aum'], [105470.07, 79006.06, 91342.93, 73486.43, 57237.87])
check('AUM by state', 'LoanBook', lb.k['stot'], [105470.07, 79006.06, 91342.93, 73486.43, 57237.87])
check('Disbursements', 'LoanBook', lb.k['dis'], [29330.34, 18333.46, 45795.33, 39331.24, 37024.30])
check('Gross loans by stage', 'AssetQuality', aq.k['g'], [105470.07, 79006.06, 91342.93, 73486.43, 57237.87])
check('Borrowings', 'Funding_Capital', bc.k['tb'], [89089.69, 61349.65, 73740.97, 56292.42, 39958.07])
ck.row('Balance sheet balances', ['=BS!%s%d' % (c, bs.k['chk']) for c in COL])
ck.row('Cash flow closing cash vs BS', ['=CashFlow!%s%d' % (c, cf.k['chk']) for c in COL])
ck.row('Loans net = gross loans - ECL', ['=ROUND(BS!{c}%d-(AssetQuality!{c}%d-AssetQuality!{c}%d),1)'.format(c=c) % (bs.k['loans'], aq.k['g'], aq.k['p']) for c in COL])
ck.row('Shareholding total vs 133,322,293', ['=Shareholding!B%d-133322293' % sh_total], INT)

# order and print setup
order = ['Issue_Valuation', 'PL', 'BS', 'CashFlow', 'Ratios', 'LoanBook', 'AssetQuality', 'Funding_Capital', 'Operations', 'Shareholding', 'Peers', 'Industry_Flags', 'Checks']
wb._sheets = [wb[n] for n in order]
for ws in wb.worksheets:
    ws.freeze_panes = 'B4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved')
