import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'InCred Holdings - IPO Data Collection.xlsx')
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

# All arrays are in RHP order: H1FY27, H1FY26, FY26, FY25, FY24 (Rs million; shown in Rs crore)
# ---------------------------------------------------------------- P&L
pl = Sheet('PL', 'InCred Holdings - Restated Consolidated Statement of Profit and Loss', UNIT)
pl.head('Particulars')
pl.sec('Income')
pl.mn('Interest on loans', [13858.83, 10474.70, 22457.39, 16707.02, 11664.83], 'il')
pl.mn('Interest on investments (amortised cost and FVOCI)', [346.04, 263.32, 610.83, 105.53, 200.15], 'ii2')
pl.mn('Interest on bank deposits', [132.15, 153.29, 250.69, 112.35, 70.94], 'idp')
pl.f('Interest income', 'SUM({c}{il}:{c}{idp})', key='ii', bold=True)
pl.mn('Dividend income', [0, 0, 0, 4.99, 5.01], 'div')
pl.mn('Fees and commission income', [1479.35, 946.39, 2153.13, 1373.79, 330.85], 'fee')
pl.mn('Net gain on fair value changes', [92.63, 101.04, 145.70, 245.38, 133.38], 'fv')
pl.mn('Net gain/(loss) on derecognition (amortised cost)', [165.49, 109.24, -118.48, 187.15, 321.85], 'dg')
pl.f('Revenue from operations', 'SUM({c}{ii}:{c}{dg})', key='rev', bold=True)
pl.mn('Other income', [55.41, 191.16, 227.98, 201.49, 234.30], 'oi')
pl.f('Total income', '{c}{rev}+{c}{oi}', key='ti', bold=True)
pl.sec('Expenses')
pl.mn('Interest on borrowings (term loans etc.)', [3455.42, 3115.57, 6439.63, 4673.43, 3303.58], 'f1')
pl.mn('Discount on commercial paper', [201.44, 111.26, 191.59, 180.28, 93.39], 'f2')
pl.mn('Interest on debentures', [1074.81, 851.55, 1780.34, 1157.03, 982.86], 'f3')
pl.mn('Interest on inter-corporate debts', [0, 0, 0, 24.75, 51.69], 'f4')
pl.mn('Interest on pass-through certificates', [963.88, 289.64, 755.23, 165.58, 39.42], 'f5')
pl.mn('Interest on lease liabilities and other', [42.41, 26.94, 53.51, 70.60, 61.62], 'f6')
pl.f('Finance costs', 'SUM({c}{f1}:{c}{f6})', key='fc', bold=True)
pl.mn('Net loss on derecognition (amortised cost)', [0, 0, 0, 0, 376.52], 'dl')
pl.mn('Impairment on financial instruments (net of recoveries)', [1452.64, 1517.97, 3051.58, 1877.77, -187.09], 'imp', True)
pl.mn('Employee benefits expense', [2585.65, 2055.61, 4270.51, 3393.10, 2645.85], 'emp')
pl.mn('  of which share based payment', [162.32, 151.56, 297.19, 298.40, 243.27])
pl.mn('Depreciation and amortisation', [206.58, 208.97, 415.26, 183.24, 186.99], 'dep')
pl.mn('Other expenses', [1844.70, 1425.78, 3036.05, 2137.89, 1210.00], 'ox')
pl.mn('  of which collection expenses', [618.03, 507.92, 1095.87, 678.96, 347.96])
pl.mn('  of which legal and professional', [440.40, 315.90, 623.71, 497.61, 185.57])
pl.mn('  of which IT expenses', [334.00, 221.42, 461.97, 381.02, 256.36])
pl.f('Total expenses', '{c}{fc}+{c}{dl}+{c}{imp}+{c}{emp}+{c}{dep}+{c}{ox}', key='tx', bold=True)
pl.mn('Exceptional item (charge)', [0, 0, 0, 0, 201.05], 'ex')
pl.gap()
pl.f('Net total income (total income - finance cost)', '{c}{ti}-{c}{fc}', key='nti')
pl.f('Operating expenses (employee + depreciation + other)', '{c}{emp}+{c}{dep}+{c}{ox}', key='opx')
pl.f('Pre-provision operating profit', '{c}{nti}-{c}{dl}-{c}{opx}', key='ppop', bold=True)
pl.f('Profit before tax', '{c}{ti}-{c}{tx}-{c}{ex}', key='pbt', bold=True)
pl.mn('Current tax', [652.00, 119.13, 716.48, 86.06, 75.54], 'ct')
pl.mn('Deferred tax', [445.37, 578.79, 859.74, 1256.47, 829.50], 'dt')
pl.f('Profit after tax', '{c}{pbt}-{c}{ct}-{c}{dt}', key='pat', bold=True)
pl.f('Effective tax rate', '({c}{ct}+{c}{dt})/{c}{pbt}', PCT)
pl.mn('Other comprehensive income', [145.63, 31.92, 96.30, -68.25, -25.23], 'oci')
pl.rhp('EPS basic (Rs; H1 not annualised)', [4.91, 2.98, 6.37, 5.81, 5.07], RS, 'eps')
pl.rhp('EPS diluted (Rs; H1 not annualised)', [4.79, 2.91, 6.21, 5.58, 4.87], RS, 'epsd')
pl.note('Source: RHP restated statements and notes 22-29. Rs crore. FY24 PAT includes a Rs 1.2 cr loss to non-controlling interest.')

# ---------------------------------------------------------------- BS
bs = Sheet('BS', 'InCred Holdings - Restated Consolidated Balance Sheet', UNIT)
bs.head('As at period end')
bs.sec('Assets')
bs.mn('Cash and cash equivalents', [8363.33, 2852.47, 5519.36, 6693.65, 849.70], 'a1')
bs.mn('Other bank balances', [3484.05, 2025.72, 2744.95, 1723.47, 832.40], 'a2')
bs.mn('Derivative financial instruments', [1345.47, 380.71, 1211.31, 88.41, 87.89], 'a3')
bs.mn('Trade receivables', [158.35, 160.35, 112.93, 168.03, 0], 'a4')
bs.mn('Loans (net of ECL)', [160657.60, 115918.59, 137319.29, 104870.21, 72587.76], 'loans')
bs.mn('Investments', [13718.29, 9008.73, 4695.46, 5151.24, 6126.71], 'inv')
bs.mn('Other financial assets', [1066.01, 1424.45, 1076.14, 1212.88, 1071.30], 'a7')
bs.f('Total financial assets', 'SUM({c}{a1}:{c}{a7})', key='tfa', bold=True)
bs.mn('Current tax assets', [179.92, 150.19, 174.44, 348.56, 465.82], 'n1')
bs.mn('Deferred tax assets', [1301.56, 2113.60, 1795.92, 2703.11, 3949.71], 'n2')
bs.mn('Property, plant and equipment', [486.83, 520.97, 485.43, 550.66, 503.13], 'n3')
bs.mn('Capital work-in-progress', [3.64, 21.51, 15.02, 23.02, 33.66], 'n4')
bs.mn('Goodwill', [708.30, 760.25, 708.30, 664.56, 664.56], 'n5')
bs.mn('Other intangible assets', [345.08, 578.26, 458.71, 18.99, 39.34], 'n6')
bs.mn('Other non-financial assets', [907.06, 737.31, 884.17, 788.50, 464.20], 'n7')
bs.f('Total assets', '{c}{tfa}+SUM({c}{n1}:{c}{n7})', key='ta', bold=True)
bs.sec('Liabilities')
bs.mn('Derivative financial liabilities', [636.74, 314.49, 456.86, 214.53, 226.60], 'l0')
bs.mn('Trade payables', [146.17, 90.67, 82.56, 32.31, 27.19], 'l1')
bs.mn('Debt securities', [30171.85, 18480.05, 23022.23, 17759.96, 9698.95], 'ds')
bs.mn('Borrowings (other than debt securities)', [110977.46, 73535.57, 86659.03, 65825.14, 40472.59], 'bor')
bs.mn('Other financial liabilities', [3225.01, 2988.95, 3018.47, 2908.86, 3138.56], 'l4')
bs.mn('Current tax liabilities', [121.46, 0, 151.77, 14.25, 0], 'l5')
bs.mn('Provisions', [216.91, 123.27, 175.61, 106.72, 84.06], 'l6')
bs.mn('Other non-financial liabilities', [170.20, 82.40, 145.09, 110.87, 160.50], 'l7')
bs.f('Total liabilities', 'SUM({c}{l0}:{c}{l7})', key='tl', bold=True)
bs.sec('Equity')
bs.mn('Equity share capital', [6572.83, 6554.38, 6559.45, 6475.17, 6418.18], 'sc')
bs.mn('Other equity', [40486.85, 34483.31, 36930.36, 31557.48, 27449.55], 'oe')
bs.f('Total equity', '{c}{sc}+{c}{oe}', key='eq', bold=True)
bs.f('Total liabilities and equity', '{c}{tl}+{c}{eq}', key='tle', bold=True)
bs.f('Check: assets - liabilities and equity', 'ROUND({c}{ta}-{c}{tle},1)', key='chk')
bs.gap()
bs.rhp('Net asset value per share (Rs)', [71.60, 62.61, 66.30, 58.74, 52.77], RS, 'nav')
bs.note('Source: RHP restated statement of assets and liabilities; NAV per RHP.')

# ---------------------------------------------------------------- Cash flow
cf = Sheet('CashFlow', 'InCred Holdings - Restated Cash Flow (summary)', UNIT)
cf.head('Particulars')
cf.mn('Profit before tax', [4302.36, 2635.85, 5733.54, 5074.03, 3995.43])
cf.mn('Net (increase) in loans', [-24494.05, -12346.59, -34948.93, -33638.18, -18297.01])
cf.mn('Net cash from operating activities', [-19371.18, -8323.98, -26874.42, -28157.45, -13725.55], 'cfo')
cf.mn('Net cash from investing activities', [-9035.45, -3855.73, -381.58, 231.37, -5397.39], 'cfi')
cf.mn('Equity raised', [56.95, 67.82, 90.55, 234.78, 5081.28])
cf.mn('Debt securities raised', [14681.00, 5449.60, 9867.60, 12430.00, 7994.62])
cf.mn('Debt securities repaid', [-7581.26, -4719.71, -4634.77, -4143.54, -9814.68])
cf.mn('Other borrowings raised', [52556.10, 22633.08, 53134.55, 48284.31, 25789.92])
cf.mn('Other borrowings repaid', [-28426.18, -15086.64, -32334.98, -22248.24, -12993.48])
cf.mn('Net cash from financing activities', [31250.60, 8308.28, 26051.46, 34472.72, 15973.94], 'cff')
cf.f('Net change in cash', '{c}{cfo}+{c}{cfi}+{c}{cff}', key='net', bold=True)
cf.mn('Opening cash (plus cash acquired)', [5519.36, 6723.90, 6723.90, 147.00, 3296.01], 'op')
cf.f('Closing cash', '{c}{op}+{c}{net}', key='cl', bold=True)
cf.f('Check: closing cash - balance sheet (FY24 net of Rs 70 cr overdraft)', "ROUND({c}{cl}-BS!{c}%d,1)" % bs.k['a1'], key='chk')
cf.note('Source: RHP restated cash flow statement.')

# ---------------------------------------------------------------- Ratios as reported
rt = Sheet('Ratios', 'InCred Holdings - Key ratios as reported in the RHP', 'H1 ratios annualised except balance sheet items and EPS.')
rt.head('Ratio')
for n, d in [('Interest on loans / average AUM', [16.31, 15.88, 15.78, 15.45, 15.45]), ('Average cost of borrowings (monthly average)', [9.41, 10.20, 9.90, 10.08, 10.42]),
             ('Net interest margin (on average AUM)', [10.12, 9.85, 9.91, 9.85, 9.80]), ('Net total income / average AUM', [12.23, 11.89, 11.60, 11.71, 11.16]),
             ('Opex / average AUM', [5.46, 5.59, 5.43, 5.29, 5.35]), ('Opex / adjusted net total income', [44.62, 47.05, 46.78, 45.11, 50.21]),
             ('Credit cost / average AUM', [1.71, 2.30, 2.14, 1.74, -0.25]), ('Credit cost excl. legacy wholesale book', [2.24, 2.39, 2.21, 2.03, 1.73]),
             ('Effective tax rate', [25.51, 26.48, 27.49, 26.46, 22.65]), ('Return on average AUM', [3.77, 2.94, 2.92, 3.45, 4.09]),
             ('Return on equity', [14.16, 9.80, 10.20, 10.38, 10.41]), ('Return on tangible equity', [15.04, 10.73, 11.06, 11.69, 12.57]),
             ('Portfolio yield', [18.75, 18.30, 18.06, 17.92, 17.74]), ('Disbursement yield', [21.29, 21.68, 21.37, 21.55, 20.71])]:
    rt.pc(n, d)
rt.note('Source: RHP Selected Statistical Information and Basis for the Offer Price.')

# ---------------------------------------------------------------- Loan book
lb = Sheet('LoanBook', 'InCred Holdings - AUM, gross loans, disbursements and product metrics', UNIT)
PROD = [('p', 'Personal loans'), ('s', 'Student (education) loans'), ('b', 'Secured business loans'), ('m', 'Specialised MSME'), ('f', 'Lending to financial institutions'), ('o', 'Others (discontinued, inter-corporate deposits)')]
AUM = {'p': [104167.00, 73821.14, 89083.38, 61726.03, 39162.15], 's': [33227.34, 32046.92, 31892.39, 29421.84, 19317.82],
       'b': [20732.13, 11594.96, 15466.10, 8927.55, 6683.65], 'm': [13733.14, 11073.96, 12481.73, 10851.39, 10529.37],
       'f': [7506.06, 6896.22, 9714.29, 8194.62, 8164.31], 'o': [1628.54, 2591.86, 171.96, 6729.31, 6530.14]}
GL = {'p': [96862.18, 63581.62, 80688.59, 50554.92, 29410.08], 's': [26563.05, 23987.91, 24234.54, 22755.84, 13989.85],
      'b': [19041.30, 11370.09, 14071.38, 8693.46, 6381.96], 'm': [13733.14, 11073.96, 12481.73, 10851.39, 10529.37],
      'f': [7506.06, 6896.22, 9714.29, 8194.62, 8164.31], 'o': [1628.54, 2591.86, 171.96, 6729.31, 6016.86]}
DIS = {'p': [41377.03, 27177.86, 63241.99, 50576.57, 37746.58], 's': [3979.30, 3497.14, 5295.39, 10117.98, 9022.57],
       'b': [7112.88, 3300.30, 9660.99, 4727.07, 2252.85], 'm': [6265.76, 4619.94, 10945.16, 9580.04, 10311.52], 'f': [3490.00, 3470.00, 10391.80, 7984.50, 7794.80]}
for title, data, pre, tkey in [('AUM by product', AUM, 'a', 'aum'), ('Gross loans (on book) by product', GL, 'g', 'gl'), ('Disbursements by product', DIS, 'd', 'dis')]:
    lb.head(title)
    keys = [k for k, _ in PROD if k in data]
    for k, n in PROD:
        if k in data:
            lb.mn(n, data[k], pre + k)
    lb.f('Total', 'SUM({c}{%s%s}:{c}{%s%s})' % (pre, keys[0], pre, keys[-1]), key=tkey, bold=True)
    lb.gap()
for title, kind, vals in [
    ('Portfolio yield', 'pc', [[22.31, 22.56, 22.05, 22.87, 22.78], [12.59, 12.67, 12.98, 13.47, 13.88], [15.64, 15.97, 15.18, 13.23, 12.09], [15.10, 15.51, 14.97, 14.75, 14.77], [12.22, 12.94, 11.42, 12.02, 11.97]]),
    ('Disbursement yield', 'pc', [[24.44, 25.04, 24.74, 25.89, 25.80], [11.34, 12.01, 11.98, 12.01, 12.19], [15.25, 17.03, 16.31, 16.77, 14.86], [17.54, 17.77, 17.62, 16.96, 15.54], [14.34, 14.67, 14.28, 14.50, 14.46]]),
    ('Average ticket size (Rs lakh)', 'rs', [[2.28, 2.13, 2.16, 2.03, 1.55], [34.21, 34.29, 34.11, 34.34, 33.12], [20.29, 20.27, 19.00, 23.65, 35.45], [16.67, 12.46, 18.52, 10.95, 8.21], [1148.95, 880.78, 906.89, 788.94, 641.13]]),
    ('Average contractual tenor (months)', 'rs', [[45.31, 44.01, 44.33, 43.99, 42.63], [178.36, 179.38, 175.23, 179.80, 190.45], [117.19, 117.88, 114.84, 123.69, 129.89], [33.21, 32.36, 32.89, 32.53, 29.22], [19.29, 19.21, 17.20, 19.99, 21.21]])]:
    lb.head(title)
    for (k, n), d in zip(PROD[:5], vals):
        if kind == 'pc':
            lb.pc(n, d)
        else:
            lb.rhp(n, d, RS)
    lb.gap()
lb.head('Origination mix')
lb.pc('Personal loan disbursements to salaried', [95.36, 92.84, 94.72, 90.46, 88.33])
lb.pc('Personal loan disbursements, bureau score 771+', [39.98, 32.29, 32.42, 28.87, 22.17])
lb.pc('Student loan disbursements, STEM courses', [64.95, 76.09, 75.22, 85.30, 87.89])
lb.pc('Student loan disbursements, to the US', [12.48, 36.67, 36.41, 69.68, 82.33])
lb.pc('Student loan disbursements, to UK and Ireland', [54.59, 37.71, 39.31, 17.28, 7.12])
lb.note('Source: RHP Selected Statistical Information and Our Business.')

# ---------------------------------------------------------------- Asset quality
aq = Sheet('AssetQuality', 'InCred Holdings - Asset quality', UNIT)
aq.head('Gross loans by stage')
aq.mn('Stage 1', [160196.33, 115243.58, 136860.49, 104111.76, 71617.22], 'g1')
aq.mn('Stage 2', [1947.40, 1659.70, 1529.68, 1573.86, 1281.59], 'g2')
aq.mn('Stage 3', [3190.56, 2598.40, 2972.32, 2093.92, 1593.63], 'g3')
aq.f('Total gross loans', 'SUM({c}{g1}:{c}{g3})', key='g', bold=True)
aq.head('ECL allowance by stage')
aq.mn('Stage 1', [1847.18, 1419.66, 1625.18, 1121.32, 598.94], 'p1')
aq.mn('Stage 2', [678.10, 530.25, 523.11, 468.36, 338.21], 'p2')
aq.mn('Stage 3', [2151.41, 1633.18, 1894.91, 1319.65, 967.53], 'p3')
aq.f('Total ECL', 'SUM({c}{p1}:{c}{p3})', key='p', bold=True)
aq.head('Ratios')
aq.f('Gross Stage 3 %', '{c}{g3}/{c}{g}', PCT)
aq.f('Net Stage 3 %', '({c}{g3}-{c}{p3})/({c}{g}-{c}{p3})', PCT)
aq.f('Provision coverage (Stage 3)', '{c}{p3}/{c}{g3}', PCT)
aq.f('Stage 2 %', '{c}{g2}/{c}{g}', PCT)
aq.f('Stage 1 coverage', '{c}{p1}/{c}{g1}', PCT)
aq.f('Stage 2 coverage', '{c}{p2}/{c}{g2}', PCT)
aq.mn('Write-offs', [817.16, 618.07, 1373.08, 1051.32, 512.12])
aq.mn('Recoveries from written-off loans', [543.28, 101.88, 477.51, 995.72, 1546.30])
aq.pc('Collection efficiency', [98.66, 98.21, 98.46, 97.88, 97.18])
aq.pc('Gross Stage 3 - personal loans', [2.35, 2.88, 2.59, 2.82, 3.35])
aq.note('Source: RHP asset quality tables and note 27. Product-wise Stage 3 for other products is not transcribed.')

# ---------------------------------------------------------------- Funding and capital
bc = Sheet('Funding_Capital', 'InCred Holdings - Borrowings and capital', UNIT)
bc.head('Borrowings by instrument')
bc.mn('Term loans from banks', [72461.77, 53987.81, 60173.77, 50594.63, 29781.21], 'b1')
bc.mn('Term loans from other parties', [9316.65, 9424.08, 8625.34, 9999.61, 6956.54], 'b2')
bc.mn('Inter-corporate borrowings (related)', [0, 0, 0, 0, 36.00], 'b3')
bc.mn('Pass-through certificates (securitisation)', [28189.52, 7410.29, 14394.41, 5230.90, 331.16], 'b4')
bc.mn('Loans repayable on demand from banks', [1009.53, 2713.40, 3465.51, 0, 3367.68], 'b5')
bc.mn('Debentures', [24232.48, 16818.23, 20486.93, 14884.18, 9698.95], 'b6')
bc.mn('Commercial paper', [5939.37, 1661.82, 2535.30, 2875.78, 0], 'b7')
bc.f('Total borrowings', 'SUM({c}{b1}:{c}{b7})', key='tb', bold=True)
bc.rhp('Number of lenders', [55, 50, 52, 46, 38], INT)
bc.rhp('Debt / equity (x)', [3.00, 2.24, 2.52, 2.20, 1.48], X)
bc.gap()
bc.head('Capital (material subsidiary InCred Financial Services)')
bc.mn('Tier I capital', [40170.59, 32424.80, 36819.33, 29468.30, 26216.33], 't1')
bc.mn('Tier II capital', [0, 411.67, 0, 524.00, 535.90], 't2')
bc.mn('Risk weighted assets', [167470.36, 129818.75, 147844.68, 116587.26, 87894.34], 'rwa')
bc.f('CRAR', '({c}{t1}+{c}{t2})/{c}{rwa}', PCT)
bc.row('Rating (CRISIL / ICRA, long term)', ['AA- Stable'] * 5, '@')
bc.note('Source: RHP borrowings and CRAR tables. Regulatory minimum CRAR 15% (Tier I 10%).')

# ---------------------------------------------------------------- Operations
op = Sheet('Operations', 'InCred Holdings - Branches and people', 'Counts.')
op.head('Particulars')
op.rhp('Branches', [178, 153, 166, 141, 53], INT)
op.rhp('Employees', [3429, 2833, 3113, 2652, 1713], INT)
op.rhp('Lenders', [55, 50, 52, 46, 38], INT)

# ---------------------------------------------------------------- Issue
iv = Sheet('Issue_Valuation', 'InCred Holdings IPO - Terms and valuation at the price band', 'Rs crore unless stated. Price band Rs 123-130 per press reports; the price band advertisement was not obtained.', (58, 18, 18, 40))
iv.head('Offer terms', ['Floor', 'Cap'])
iv.row('Price (Rs)', [123, 130], RS, 'px')
iv.row('Fresh issue (Rs cr)', [750, 750], NUM, 'fresh')
iv.f('Fresh shares', '{c}{fresh}*1e7/{c}{px}', INT, 'fsh', cols=['B', 'C'])
iv.row('Offer for sale shares', [57234563, 57234563], INT, 'osh')
iv.f('Offer for sale (Rs cr)', '{c}{osh}*{c}{px}/1e7', key='ofs', cols=['B', 'C'])
iv.f('Total issue (Rs cr)', '{c}{fresh}+{c}{ofs}', key='tot', bold=True, cols=['B', 'C'])
iv.row('Pre-offer shares (RHP date)', [671061002, 671061002], INT, 'pre')
iv.f('Post-offer shares', '{c}{pre}+{c}{fsh}', INT, 'post', cols=['B', 'C'])
iv.f('Post-issue market cap', '{c}{post}*{c}{px}/1e7', key='mc', bold=True, cols=['B', 'C'])
iv.gap()
iv.head('Valuation multiples', ['Floor', 'Cap'])
two = ['B', 'C']
iv.f('P/E - FY26 diluted EPS', '{c}{px}/PL!$D$%d' % pl.k['epsd'], X, cols=two)
iv.f('P/E - FY26 PAT on post-issue market cap', '{c}{mc}/PL!$D$%d' % pl.k['pat'], X, cols=two)
iv.f('P/E - H1FY27 PAT annualised, post-money', '{c}{mc}/(PL!$F$%d*2)' % pl.k['pat'], X, cols=two)
iv.f('P/BV - Sep-26 NAV, pre-money', '{c}{px}/BS!$F$%d' % bs.k['nav'], X, cols=two)
iv.f('Post-money net worth at Sep-26 (before issue costs)', 'BS!$F$%d+{c}{fresh}' % bs.k['eq'], NUM, 'pnw', cols=two)
iv.f('Post-money BVPS (Rs)', '{c}{pnw}*1e7/{c}{post}', RS, 'bv', cols=two)
iv.f('P/BV - post-money', '{c}{px}/{c}{bv}', X, cols=two)
iv.f('Post-money adjusted BVPS, net of net Stage 3 (Rs)', '({c}{pnw}-(AssetQuality!$F$%d-AssetQuality!$F$%d))*1e7/{c}{post}' % (aq.k['g3'], aq.k['p3']), RS, 'abv', cols=two)
iv.f('P/ABV - post-money', '{c}{px}/{c}{abv}', X, cols=two)
iv.gap()
iv.head('Main selling shareholders', ['Shares offered', 'Cost per share (Rs)'])
for n, s, c in [('KKR India Financial Investments', 40000000, 159.98), ('Moore Strategic Ventures', 12683824, 53.87), ('Christopher Anthony Mathias', 590000, 84.27), ('All others (balance)', 57234563 - 53273824, None)]:
    r = iv.row(n, [s], INT)
    if c:
        cc = iv.ws.cell(r, 3, c)
        cc.number_format, cc.font = RS, BLUE
iv.gap()
iv.head('Timetable and structure', ['Detail'])
for n, v in [('Anchor bidding', '8-Dec-2026'), ('Bid opens / closes', '9-Dec-2026 / 11-Dec-2026'), ('Listing', 'BSE and NSE; 16-Dec-2026 per press reports'), ('Lot size', '115 shares'),
             ('Lead managers', 'IIFL Capital, InCred Capital (marketing only), Kotak Mahindra Capital, Nomura, UBS'), ('Registrar', 'MUFG Intime India'),
             ('Use of fresh issue', 'Invest in InCred Financial Services to raise Tier I capital'), ('Promoters', 'Bhupinder Singh and B Singh Holdings (not selling)'),
             ('Employee reservation', 'Up to Rs 10 cr')]:
    iv.row(n, [v], '@')
iv.note('Sources: RHP dated 2-Dec-2026; price band and listing date from press reports.')

# ---------------------------------------------------------------- Shareholding
sh = Sheet('Shareholding', 'InCred Holdings - Pre-offer shareholding (RHP date, 671,061,002 shares)', 'Post-offer columns assume the cap price Rs 130 and all offered shares sold.', (52, 18, 12, 18, 12))
sh.head('Shareholder', ['Pre-issue shares', 'Pre %', 'Post shares (cap)', 'Post %'])
holders = [('B Singh Holdings (promoter)', 106732000, 0), ('KKR India Financial Investments (selling)', 87445768, 40000000), ('MNI Ventures', 57962163, 0), ('NAAB Securities (promoter group)', 25924040, 0),
           ("V'Ocean Investments", 19491701, 0), ('Moore Strategic Ventures (selling)', 12683824, 12683824), ('Elevar AIF', 10541439, 0), ('MEMG Family Office', 10176555, 0),
           ('Zerodha Broking', 9727626, 0), ('Kamath Associates', 9727626, 0), ('Ravindran Pillai Balakrishna Pillai', 8052680, 0), ('Geetika Jain', 7693966, 0),
           ('Bhupinder Singh and rest of promoter group', 8610030, 0)]
rest = 671061002 - sum(h[1] for h in holders)
holders.append(('Other public shareholders (post: includes new investors)', rest, 57234563 - 52683824))
fresh_sh = round(750e7 / 130)
s0 = sh.r
tr = s0 + len(holders)
for i, (n, a, sold) in enumerate(holders):
    r = sh.r
    post = a - sold if i < len(holders) - 1 else '=%d-SUM(D%d:D%d)' % (671061002 + fresh_sh, s0, r - 1)
    sh.row(n, [a, '=B%d/$B$%d' % (r, tr), post, '=D%d/$D$%d' % (r, tr)], INT)
    sh.ws.cell(r, 3).number_format = sh.ws.cell(r, 5).number_format = PCT
sh.row('Total', ['=SUM(%s%d:%s%d)' % (c, s0, c, tr - 1) for c in 'BCDE'], INT, bold=True)
sh.ws.cell(tr, 3).number_format = sh.ws.cell(tr, 5).number_format = PCT
sh.note('Promoter and promoter group: 141,266,070 shares (21.05%). The promoters do not sell in the offer.')

# ---------------------------------------------------------------- Peers
pr = Sheet('Peers', 'Listed peers as chosen in the RHP (FY26)', 'Prices at 25-Nov-2026 close (RHP). Definitions differ by company; see RHP notes.', (46, 14, 14, 14, 14, 14, 14, 14, 14))
names = ['InCred (cap)', 'Bajaj Fin', 'HDB Fin', 'AB Capital', 'Poonawalla', 'SBI Card', 'Five-Star', 'SBFC']
pr.head('Valuation', names)
cp = pr.row('Price (Rs)', ['=Issue_Valuation!C%d' % iv.k['px'], 1131.35, 557.85, 422.00, 513.45, 589.00, 426.00, 85.40], RS)
pr.row('EPS diluted FY26 (Rs)', ['=PL!D%d' % pl.k['epsd'], 30.51, 30.88, 14.24, 6.82, 22.77, 37.25, 4.10], RS)
pr.row('NAV per share Mar-26 (Rs)', ['=BS!D%d' % bs.k['nav'], 186.45, 247.56, 138.11, 123.26, 165.18, 248.32, 32.73], RS)
pr.row('P/E (x)', ['=%s%d/%s%d' % (c, cp, c, cp + 1) for c in 'BCDEFGHI'], X)
pr.row('P/B (x)', ['=%s%d/%s%d' % (c, cp, c, cp + 2) for c in 'BCDEFGHI'], X)
pr.row('Peer simple average P/E', ['=AVERAGE(C%d:I%d)' % (cp + 3, cp + 3)], X, bold=True)
pr.row('Peer simple average P/B', ['=AVERAGE(C%d:I%d)' % (cp + 4, cp + 4)], X, bold=True)
pr.note('InCred P/E and P/B here are on pre-issue per-share figures. RHP peer average P/E 31.17x, P/B 3.35x.')
pr.gap()
pr.head('Operating KPIs, FY26', names)
for label, vals, kind, sc in [
        ('AUM (Rs cr)', [158809.86, 3729860, 1187330, 1599160, 603480, 307400.40, 132246, 112700], NUM, 0.1),
        ('AUM growth', [26.19, 20.77, 10.69, 26.56, 69.37, -6.69, 11.35, 29.00], PCT, 0.01),
        ('Net interest margin', [9.91, 11.72, 7.96, 6.06, 8.65, 11.20, 19.86, 10.33], PCT, 0.01),
        ('Cost of borrowings', [9.90, 7.60, 7.31, 6.62, 7.73, 6.70, 9.21, 8.85], PCT, 0.01),
        ('Opex / average AUM', [5.43, 4.88, 3.79, 1.93, 4.59, 14.60, 6.60, 4.19], PCT, 0.01),
        ('Credit cost / average AUM', [2.14, 2.73, 2.49, 1.18, 2.30, 8.60, 1.72, 1.27], PCT, 0.01),
        ('Return on AUM', [2.92, 5.34, 2.19, 2.25, 1.16, 3.20, 8.68, 4.58], PCT, 0.01),
        ('Return on equity', [10.20, 18.76, 13.94, 15.10, 5.91, 14.60, 16.06, 14.18], PCT, 0.01),
        ('Gross Stage 3', [2.10, 1.27, 2.44, 1.33, 1.44, 2.41, 3.37, 2.61], PCT, 0.01),
        ('Net Stage 3', [0.77, 0.52, 1.09, 0.70, 0.74, 1.04, 2.00, 1.54], PCT, 0.01),
        ('Provision coverage', [63.75, 60.00, 55.53, 47.80, 49.00, 57.60, 41.40, 41.64], PCT, 0.01),
        ('CRAR', [24.90, 21.55, 21.40, 16.79, 16.83, 25.50, 51.89, 32.84], PCT, 0.01),
        ('Debt / equity (x)', [2.52, 3.13, 5.00, 4.82, 4.67, 2.79, 1.11, 1.92], X, 1)]:
    pr.row(label, vals, kind, scale=sc)
pr.note('Aditya Birla Capital figures are for its NBFC business. SBI Card AUM is interest-earning receivables.')

# ---------------------------------------------------------------- Industry & flags
nt = Sheet('Industry_Flags', 'Industry outlook (industry report in the RHP) and points to examine', 'For use in the model and write-up.', (34, 120))
nt.head('Industry', ['Detail'])
for a, b in [('Systemic credit', 'About 13-14% CAGR expected, fiscals 2027-29'), ('Personal loans', '16-18% CAGR expected FY26-29; NBFC personal loan book grew about 30% CAGR FY19-26'),
             ('MSME credit', '21-22% CAGR expected FY26-29'), ('Loan against property', '19-21% CAGR expected FY26-29'),
             ('Education loans', 'Outstanding Rs 2,165 bn in FY25 (about 17% CAGR from FY20); overseas loans dominate the NBFC book')]:
    nt.row(a, [b], '@')
nt.gap()
nt.head('Points to examine', ['Observation from the data collected'])
for a, b in [('Growth', 'AUM +31% YoY at Sep-26, disbursements +48%; personal loans 58% of AUM (43% in FY24)'),
             ('Unsecured exposure', 'Personal and student loans are 76% of AUM'),
             ('Student loans', 'Disbursements fell 48% in FY26; book is long tenor and young'),
             ('Credit cost', 'H1FY27 1.71% includes recoveries from the legacy wholesale book; 2.24% excluding it'),
             ('Returns', 'RoE 10.2% in FY26, 14.2% annualised H1FY27; the fresh Rs 750 cr adds to capital'),
             ('Leverage', 'Debt/equity 3.0x at Sep-26 against 1.5x in FY24; CRAR 24.0% (all Tier I)'),
             ('Securitisation', 'PTC share of borrowings up from 6% (FY25) to 20% (Sep-26)'),
             ('Deferred tax asset', 'Down from Rs 395 cr (FY24) to Rs 130 cr as past losses are used'),
             ('Offer for sale', 'KKR sells 4.0 cr shares at Rs 123-130 against a stated cost of Rs 159.98'),
             ('Related party', 'InCred Capital, a group company, is a book running lead manager (marketing only)'),
             ('Not collected', 'Price band advertisement, quarterly P&L, ALM table, litigation detail')]:
    nt.row(a, [b], '@')
for r in nt.ws.iter_rows(min_col=2, max_col=2):
    for c in r:
        c.alignment = Alignment(wrap_text=True, vertical='top')

# ---------------------------------------------------------------- Checks
ck = Sheet('Checks', 'Tie-out: workbook formulas against totals printed in the RHP', 'Difference in Rs crore. All should be zero within rounding.')
ck.head('Check (formula minus RHP figure)')
def check(label, sheet, row, printed):
    v = printed[::-1]
    ck.row(label, ['=ROUND(%s!%s%d-%s,1)' % (sheet, c, row, round(x * 0.1, 4)) for c, x in zip(COL, v)], NUM)
check('Interest income', 'PL', pl.k['ii'], [14337.02, 10891.31, 23318.91, 16924.90, 11935.92])
check('Total income', 'PL', pl.k['ti'], [16129.90, 12239.14, 25727.24, 18937.70, 12961.31])
check('Finance costs', 'PL', pl.k['fc'], [5737.96, 4394.96, 9220.30, 6271.67, 4532.56])
check('Profit before tax', 'PL', pl.k['pbt'], [4302.36, 2635.85, 5733.54, 5074.03, 3995.43])
check('Profit after tax', 'PL', pl.k['pat'], [3204.98, 1937.93, 4157.32, 3731.50, 3090.39])
check('Total assets', 'BS', bs.k['ta'], [192725.49, 136653.10, 157201.43, 125005.29, 87676.18])
check('Total equity', 'BS', bs.k['eq'], [47059.68, 41037.69, 43489.81, 38032.65, 33867.73])
check('AUM by product', 'LoanBook', lb.k['aum'], [180994.22, 138025.06, 158809.86, 125850.74, 90387.45])
check('Gross loans by product', 'LoanBook', lb.k['gl'], [165334.29, 119501.67, 141362.49, 107779.54, 74492.44])
check('Disbursements', 'LoanBook', lb.k['dis'], [62224.97, 42065.24, 99535.34, 82986.15, 67128.32])
check('Gross loans by stage', 'AssetQuality', aq.k['g'], [165334.29, 119501.67, 141362.49, 107779.54, 74492.44])
check('Borrowings by instrument', 'Funding_Capital', bc.k['tb'], [141149.31, 92015.62, 109681.26, 83585.10, 50171.54])
ck.row('Borrowings: instruments less balance sheet', ['=ROUND(Funding_Capital!%s%d-BS!%s%d-BS!%s%d,1)' % (c, bc.k['tb'], c, bs.k['ds'], c, bs.k['bor']) for c in COL])
ck.row('Balance sheet balances', ['=BS!%s%d' % (c, bs.k['chk']) for c in COL])
ck.row('Cash flow closing cash vs BS', ['=CashFlow!%s%d' % (c, cf.k['chk']) for c in COL])
ck.row('Loans net = gross loans - ECL', ['=ROUND(BS!%s%d-(AssetQuality!%s%d-AssetQuality!%s%d),1)' % (c, bs.k['loans'], c, aq.k['g'], c, aq.k['p']) for c in COL])

order = ['Issue_Valuation', 'PL', 'BS', 'CashFlow', 'Ratios', 'LoanBook', 'AssetQuality', 'Funding_Capital', 'Operations', 'Shareholding', 'Peers', 'Industry_Flags', 'Checks']
wb._sheets = [wb[n] for n in order]
for ws in wb.worksheets:
    ws.freeze_panes = 'B4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved', OUT)
