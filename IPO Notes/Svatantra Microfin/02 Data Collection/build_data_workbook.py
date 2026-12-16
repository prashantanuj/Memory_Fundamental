"""Svatantra Microfin IPO data collection. Source: RHP dated 10-Dec-2026 (restated consolidated).
Money is typed in Rs million as printed in the RHP and written in Rs crore (/10)."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Svatantra Microfin - IPO Data Collection.xlsx')
wb = Workbook()
wb.remove(wb.active)
HDR = PatternFill('solid', fgColor='1F3864')
SEC = PatternFill('solid', fgColor='D9E1F2')
NUM = '#,##0.0;(#,##0.0);-'
INT = '#,##0;(#,##0);-'
PCT = '0.00%;(0.00%);-'
RS = '#,##0.00'
X = '0.00"x"'
PER = ['FY24', 'FY25', 'FY26', 'H1FY26', 'H1FY27']
COL = 'BCDEF'


def F(**kw):
    return Font(name='Arial', size=kw.pop('size', 9), **kw)


class Sheet:
    def __init__(self, name, title, unit='Rs crore unless stated', widths=(58, 14, 14, 14, 14, 14, 14)):
        self.ws = wb.create_sheet(name)
        self.ws.sheet_view.showGridLines = False
        for i, w in enumerate(widths):
            self.ws.column_dimensions['ABCDEFGHI'[i]].width = w
        self.ws['A1'] = title
        self.ws['A1'].font = F(size=12, bold=True, color='1F3864')
        self.ws['A2'] = unit
        self.ws['A2'].font = F(italic=True, color='595959')
        self.r = 4
        self.k = {}

    def head(self, label, cols=PER):
        for i, v in enumerate([label] + list(cols), 1):
            c = self.ws.cell(self.r, i, v)
            c.fill = HDR
            c.font = F(bold=True, color='FFFFFF')
            c.alignment = Alignment(wrap_text=True, vertical='center')
        self.r += 1

    def sec(self, label, n=6):
        for i in range(1, n + 1):
            self.ws.cell(self.r, i).fill = SEC
        self.ws.cell(self.r, 1, label).font = F(bold=True)
        self.r += 1

    def row(self, key, label, vals, fmt=NUM, mn=False, bold=False):
        self.ws.cell(self.r, 1, label).font = F(bold=bold)
        for i, v in enumerate(vals):
            if v is None:
                continue
            c = self.ws.cell(self.r, i + 2)
            if mn and isinstance(v, (int, float)):
                v = v / 10
            c.value = v
            c.number_format = fmt
            c.alignment = Alignment(wrap_text=isinstance(v, str) and len(v) > 14, vertical='top')
            isf = isinstance(v, str) and v.startswith('=')
            c.font = F(bold=bold, color='000000' if isf else '0000FF')
        if key:
            self.k[key] = self.r
        self.r += 1

    def m(self, key, label, vals, bold=False):
        self.row(key, label, vals, NUM, True, bold)

    def total(self, key, label, keys):
        self.row(key, label, ['=' + '+'.join(f'{c}{self.k[k]}' for k in keys) for c in COL], NUM, False, True)

    def note(self, text):
        self.ws.cell(self.r, 1, text).font = F(italic=True, color='595959')
        self.r += 1

    def gap(self):
        self.r += 1


# ------------------------------------------------------------------ Issue
s = Sheet('Issue', 'SVATANTRA MICROFIN LIMITED - OFFER DETAILS', 'RHP dated 10-Dec-2026; price terms from press reports (price band advertisement not obtained)', (52, 80))
s.head('Item', ['Detail'])
for a, b in [('Price band (press reports)', 'Rs 104 to Rs 110 per share, face value Rs 10'), ('Lot size (press reports)', '136 shares'),
             ('Anchor bidding', '15-Dec-2026; about Rs 631 crore reportedly allotted'), ('Bid period', '16 to 18 December 2026'),
             ('Allotment / listing (press reports)', '21 December / 23 December 2026, BSE and NSE'),
             ('Offer size', 'Up to Rs 2,115 crore'), ('Fresh issue', 'Up to Rs 1,365 crore'), ('Offer for sale', 'Up to Rs 750 crore'),
             ('Selling shareholders', 'Violicina Rs 532.4 cr; Multiples Fund III Rs 115.0 cr; Multiples Gift Fund IV Rs 53.0 cr; Multiples Fund IV Rs 49.6 cr'),
             ('Employee reservation', 'Up to Rs 12.1 crore'), ('Allocation', 'Book built under Regulation 6(1): QIB up to 50%, NII at least 15%, retail at least 35%'),
             ('Use of fresh issue', 'Augment Tier I capital for onward lending; offer expenses'),
             ('Book running lead managers', 'Axis Capital, Avendus Capital, IIFL Capital, Kotak Mahindra Capital, SBI Capital Markets'),
             ('Registrar', 'MUFG Intime India'), ('DRHP', 'August 2026 (Rs 3,000 crore issue: Rs 1,500 cr fresh, Rs 1,500 cr sale); SEBI observations 27-Nov-2026'),
             ('Promoters', 'Ananyashree (Ananya) Birla and Antimatter Media Private Limited'),
             ('Credit rating', 'CRISIL AA/Stable (3-Jul-2026); CARE AA/Stable (23-Apr-2026)')]:
    s.row(None, a, [b])
s.gap()
s.head('Price at cap', ['Value'])
for k, a, v, f in [('px', 'Cap price (Rs)', 110, RS), ('fresh', 'Fresh issue (Rs crore)', 1365, NUM), ('pre', 'Shares before the offer (crore)', 80.3076694, RS),
                   ('new', 'New shares (crore)', None, RS), ('mcap', 'Post-issue market cap (Rs crore)', None, NUM)]:
    if k == 'new':
        v = f'=B{s.k["fresh"]}/B{s.k["px"]}'
    if k == 'mcap':
        v = f'=B{s.k["px"]}*(B{s.k["pre"]}+B{s.k["new"]})'
    s.row(k, a, [v], f)

# ------------------------------------------------------------------ PL
p = Sheet('PL', 'PROFIT AND LOSS (restated consolidated)')
p.head('Rs crore')
p.m('il', 'Interest on loans (incl. employee and other loans)', [21726.53, 31197.01, 36876.80, 16556.25, 26076.94])
p.m('it', 'Interest on deposits, reverse repo and investments', [371.49, 412.60, 548.37, 240.04, 380.10])
p.total('int', 'Interest income', ['il', 'it'])
p.m('fee', 'Fees and commission income', [135.64, 108.75, 495.49, 140.20, 379.58])
p.m('dg', 'Net gain on derecognition (direct assignment)', [1860.90, 2366.49, 3288.45, 1005.60, 912.50])
p.m('fv', 'Net gain / (loss) on fair value changes', [197.70, 325.48, -45.54, -9.01, -66.03])
p.m('oi', 'Other income (mainly write-off recoveries)', [359.74, 529.85, 679.30, 246.27, 333.35])
p.total('ti', 'Total income (net of fair value loss)', ['int', 'fee', 'dg', 'fv', 'oi'])
p.m('f1', 'Interest on borrowings other than debt securities', [8257.93, 10998.32, 11003.35, 5009.23, 6576.13])
p.m('f2', 'Interest on debt securities and subordinated debt', [1105.85, 1231.93, 1269.17, 649.57, 1188.13])
p.m('f3', 'Lease and other borrowing costs', [306.95, 176.02, 187.84, 104.09, 86.17])
p.total('fc', 'Finance costs', ['f1', 'f2', 'f3'])
p.m('emp', 'Employee benefit expenses', [4093.93, 7419.79, 9421.83, 4340.38, 5759.12])
p.m('dep', 'Depreciation and amortisation', [161.92, 268.66, 322.63, 154.05, 190.98])
p.m('oth', 'Other expenses', [2035.37, 3714.67, 4867.25, 2225.74, 3127.40])
p.total('opx', 'Operating expenses', ['emp', 'dep', 'oth'])
p.m('imp', 'Impairment on financial instruments', [4159.65, 5279.13, 6227.54, 3608.10, 2147.07])
p.row('pbt', 'Profit before tax', [f'={c}{p.k["ti"]}-{c}{p.k["fc"]}-{c}{p.k["opx"]}-{c}{p.k["imp"]}' for c in COL], NUM, False, True)
p.m('tax', 'Tax expense', [1079.02, 1397.74, 2049.27, 502.18, 1988.38])
p.row('pat', 'Profit after tax', [f'={c}{p.k["pbt"]}-{c}{p.k["tax"]}' for c in COL], NUM, False, True)
p.row(None, 'Basic EPS (Rs)', [7.21, 8.18, 9.17, 2.24, 8.66], RS)
p.row(None, 'Diluted EPS (Rs)', [7.17, 8.15, 9.13, 2.23, 8.54], RS)
p.note('Half-year figures are not annualised. FY24 includes Chaitanya India Fin Credit from November 2023; comparatives restated for the 2025 amalgamation.')

# ------------------------------------------------------------------ BS
b = Sheet('BS', 'BALANCE SHEET (restated consolidated)')
b.head('Rs crore')
b.sec('Equity and liabilities')
for k, n, v in [('sc', 'Equity share capital', [2120.46, 4922.75, 8030.77, 4922.75, 8030.77]), ('pend', 'Shares pending issuance', [2101.33, 2155.60, 0, 2155.60, 0]),
                ('ccps', 'Compulsorily convertible preference shares', [11000, 0, 0, 0, 0]), ('oe', 'Other equity', [8476.27, 28618.84, 39349.30, 30217.16, 46555.48]),
                ('debt', 'Debt securities', [4305.24, 3902.40, 23189.12, 9872.56, 19172.05]), ('borb', 'Term loans from banks', [94315.98, 96155.73, 144705.06, 99795.95, 157288.17]),
                ('boro', 'Term loans from others', [24120.52, 13503.06, 12046.84, 13300.07, 9127.04]), ('sub', 'Subordinated liabilities', [6431.08, 6322.52, 6191.61, 6386.86, 5635.92]),
                ('pay', 'Trade and other payables', [279.12, 383.05, 801.40, 668.15, 636.64]), ('lease', 'Lease liabilities', [246.95, 211.05, 240.74, 288.31, 328.11]),
                ('ofl', 'Other financial liabilities', [2916.88, 2433.67, 3034.82, 2507.86, 2943.19]), ('prov', 'Provisions', [356.15, 485.52, 568.00, 572.83, 721.56]),
                ('onf', 'Other non-financial liabilities', [127.19, 203.41, 175.59, 115.78, 118.18]), ('ctl', 'Current tax liabilities', [19.61, 40.70, 40.58, 61.10, 162.90])]:
    b.m(k, n, v)
b.total('tle', 'Total equity and liabilities', ['sc', 'pend', 'ccps', 'oe', 'debt', 'borb', 'boro', 'sub', 'pay', 'lease', 'ofl', 'prov', 'onf', 'ctl'])
b.sec('Assets')
for k, n, v in [('cash', 'Cash and cash equivalents', [14419.53, 7289.60, 21451.46, 5779.72, 5082.63]), ('obb', 'Other bank balances', [1146.46, 1512.34, 3026.92, 1750.65, 3979.81]),
                ('der', 'Derivative financial instruments', [0, 54.01, 256.91, 109.85, 196.15]), ('rec', 'Receivables', [87.05, 57.76, 126.06, 65.71, 217.06]),
                ('loans', 'Loans (net)', [135414.32, 143342.48, 204767.62, 153988.96, 228619.34]), ('inv', 'Investments', [669.98, 947.39, 1799.97, 2903.20, 5061.94]),
                ('ofa', 'Other financial assets', [2420.11, 2580.27, 3071.38, 2330.71, 2726.74]), ('ctax', 'Current tax assets', [82.94, 368.58, 255.94, 497.31, 52.72]),
                ('dta', 'Deferred tax assets', [1422.32, 1718.81, 1639.59, 1879.44, 2250.77]), ('ppe', 'Property, plant, equipment, right-of-use and investment property', [621.91, 640.25, 679.68, 725.68, 799.77]),
                ('intg', 'Intangible assets (incl. under development)', [59.92, 233.44, 344.27, 238.20, 371.24]), ('onfa', 'Other non-financial assets', [472.24, 593.37, 954.03, 595.55, 1361.84])]:
    b.m(k, n, v)
b.total('ta', 'Total assets', ['cash', 'obb', 'der', 'rec', 'loans', 'inv', 'ofa', 'ctax', 'dta', 'ppe', 'intg', 'onfa'])

# ------------------------------------------------------------------ Cash flow
c = Sheet('Cash Flow', 'CASH FLOW SUMMARY')
c.head('Rs crore')
c.m('cfo', 'Operating activities', [-11492.46, -4277.97, -53926.07, -8390.72, -16901.82])
c.m('cfi', 'Investing activities', [-10063.45, -516.22, -2578.53, -2249.86, -4345.10])
c.m('cff', 'Financing activities', [25666.62, -2335.74, 70666.46, 9130.70, 4878.09])
c.total('net', 'Net change in cash', ['cfo', 'cfi', 'cff'])
c.m('close', 'Closing cash and cash equivalents', [14419.53, 7289.60, 21451.46, 5779.72, 5082.63])
c.note('Negative operating cash flow reflects loan book growth, funded by borrowings and equity.')

# ------------------------------------------------------------------ Loan book
l = Sheet('Loan Book', 'AUM, DISBURSEMENT AND MIX')
l.head('Rs crore')
l.m('aum', 'AUM (on and off book)', [164716.12, 171744.56, 238177.77, 180623.27, 259326.68], True)
l.m('am', 'AUM - microfinance', [144378.72, 149020.66, 210932.22, 156499.78, 228546.84])
l.m('ah', 'AUM - housing finance and LAP (subsidiary)', [20337.40, 22723.90, 27245.55, 24123.49, 30779.84])
l.m('asg', 'Assigned and co-lent assets (off book)', [23547.98, 21611.41, 27208.20, 20125.42, 23491.82])
l.m('dis', 'Disbursements (excl. discontinued corporate loans)', [97298.76, 131916.90, 202419.85, 73256.60, 103520.24], True)
l.row('hsh', 'Housing share of disbursements', [0.0785, 0.0431, 0.0422, 0.0456, 0.0542], PCT)
l.m('gl', 'Gross on-book loans', [141870.18, 150210.48, 211412.73, 160739.87, 235748.57], True)
l.m('glm', 'Gross loans - microfinance', [121586.38, 127522.25, 184182.01, 136472.12, 205410.35])
l.m('mort', 'Secured mortgage housing loans', [17181.88, 18725.06, 20143.48, 19228.85, 21586.20])
l.m('nhl', 'Secured non-housing loans', [3108.58, 3956.54, 7082.84, 5033.14, 8748.32])
l.row(None, 'Secured share of AUM', [0.1235, 0.1323, 0.1144, 0.1336, 0.1187], PCT)
l.gap()
l.sec('State mix, % of AUM')
for n, v in [('Bihar', [.1816, .1880, .2039, .1928, .2041]), ('Uttar Pradesh', [.1431, .1476, .1634, .1488, .1606]), ('Maharashtra', [.1562, .1514, .1365, .1464, .1354]),
             ('Karnataka', [.1226, .1301, .1177, .1197, .1158]), ('West Bengal', [.0506, .0511, .0543, .0544, .0565]), ('Rajasthan', [.0705, .0689, .0581, .0683, .0554]),
             ('Madhya Pradesh', [.0669, .0591, .0595, .0630, .0553]), ('Jharkhand', [.0427, .0380, .0429, .0396, .0425]), ('Tamil Nadu', [.0290, .0336, .0350, .0334, .0394]), ('Gujarat', [.0534, .0510, .0372, .0457, .0360])]:
    l.row(None, n, v, PCT)
l.gap()
l.sec('Microfinance borrower indebtedness, % of AUM by unsecured debt')
for n, v in [('Up to Rs 50,000', [.2124, .1922, .1665, .1967, .1544]), ('Rs 50,000 to 1 lakh', [.3054, .3111, .2706, .3376, .2719]),
             ('Rs 1 lakh to 2 lakh', [.3599, .4156, .4740, .3924, .4757]), ('Above Rs 2 lakh', [.1223, .0811, .0889, .0733, .0979])]:
    l.row(None, n, v, PCT)
l.sec('Borrowers by number of lenders, % of AUM')
for n, v in [('Only the company', [.3055, .2922, .3693, .3371, .4365]), ('Company + 1', [.2574, .2902, .3684, .3398, .3711]),
             ('Company + 2', [.2003, .2357, .2211, .2426, .1656]), ('Company + 3 or more', [.2368, .1819, .0412, .0805, .0268])]:
    l.row(None, n, v, PCT)

# ------------------------------------------------------------------ Asset quality
a = Sheet('Asset Quality', 'ASSET QUALITY (consolidated unless stated)')
a.head('Rs crore')
a.m('s1', 'Stage 1 gross loans', [137927.77, 144118.99, 207056.20, 155388.01, 231493.39])
a.m('s2', 'Stage 2 gross loans', [1102.93, 2577.90, 1461.18, 1971.55, 1619.59])
a.m('s3', 'Stage 3 gross loans', [2839.48, 3513.59, 2895.35, 3380.31, 2635.59])
a.total('gl', 'Gross loans', ['s1', 's2', 's3'])
a.m('p1', 'Allowance - stage 1', [3741.33, 3293.85, 4454.71, 3695.08, 5233.41])
a.m('p2', 'Allowance - stage 2', [463.93, 1053.05, 305.47, 720.83, 255.63])
a.m('p3', 'Allowance - stage 3', [2250.60, 2521.10, 1884.93, 2335.00, 1640.19])
a.total('ecl', 'Total allowance', ['p1', 'p2', 'p3'])
a.row(None, 'Gross stage 3 %', [f'={c}{a.k["s3"]}/{c}{a.k["gl"]}' for c in COL], PCT)
a.row(None, 'Net stage 3 %', [f'=({c}{a.k["s3"]}-{c}{a.k["p3"]})/({c}{a.k["gl"]}-{c}{a.k["p3"]})' for c in COL], PCT)
a.row(None, 'Stage 3 coverage %', [f'={c}{a.k["p3"]}/{c}{a.k["s3"]}' for c in COL], PCT)
a.row(None, 'Microfinance gross stage 3 %', [0.0199, 0.0224, 0.0119, 0.0194, 0.0092], PCT)
a.row(None, 'Microfinance collection efficiency (overall)', [0.9777, 0.9693, 0.9621, 0.9536, 0.9868], PCT)
a.row(None, 'Microfinance collection efficiency (current bucket)', [0.9961, 0.9932, 0.9951, 0.9935, 0.9973], PCT)
a.m('wo', 'Loan portfolio written off (consolidated)', [3206.11, 4754.80, 6430.43, 3716.84, 1625.33])

# ------------------------------------------------------------------ Funding and capital
f = Sheet('Funding and Capital', 'BORROWINGS, CAPITAL ADEQUACY AND LIQUIDITY')
f.head('Rs crore')
f.row(None, 'Lenders (number)', [67, 57, 56, 58, 52], INT)
f.row(None, 'Floating rate share of borrowings', [0.6880, 0.8219, 0.8174, 0.8244, 0.8413], PCT)
f.row(None, 'Average cost of incremental borrowings', [0.0960, 0.0925, 0.0827, 0.0860, 0.0775], PCT)
f.sec('Capital - Svatantra Microfin (standalone, minimum CRAR 15%)')
f.m('t1', 'Tier I capital', [18735.64, 31112.58, 39121.20, 31809.76, 42269.41])
f.m('t2', 'Tier II capital', [5457.32, 4224.70, 507.78, 2693.53, 2048.69])
f.m('rwa', 'Risk weighted assets', [125685.11, 134214.07, 171373.75, 136854.80, 201350.63])
f.row(None, 'CRAR %', [f'=({c}{f.k["t1"]}+{c}{f.k["t2"]})/{c}{f.k["rwa"]}' for c in COL], PCT)
f.sec('Capital - housing finance subsidiary')
f.row(None, 'CRAR %', [0.3476, 0.3193, 0.2911, 0.3117, 0.2839], PCT)
f.note('Microfinance ALM at 30-Sep-26 shows advances exceeding borrowings in every bucket up to one year taken cumulatively (RHP ALM table).')

# ------------------------------------------------------------------ Operations
o = Sheet('Operations', 'FRANCHISE AND PRODUCTIVITY')
o.head('Particulars')
o.row(None, 'Active borrowers (lakh)', [41.38, 40.75, 43.12, 40.24, 44.24], RS)
o.row(None, 'Branches', [1840, 2065, 2253, 2162, 2410], INT)
o.row(None, 'Branches - microfinance', [1815, 2020, 2123, 2063, 2267], INT)
o.row(None, 'Field officers', [11883, 15378, 16583, 15607, 18137], INT)
o.row(None, 'Districts (microfinance)', [376, 391, 394, 392, 416], INT)
o.row(None, 'Microfinance AUM per borrower (Rs)', [35190, 36938, 49441, 39303, 52238], INT)
o.row(None, 'Average microfinance ticket (Rs)', [46449, 53731, 59261, 55042, 61655], INT)
o.row(None, 'Average housing ticket (Rs)', [764752, 656471, 863110, 808063, 950152], INT)
o.row(None, 'Disbursement share to repeat borrowers (microfinance)', [0.6277, 0.6110, 0.6411, 0.6108, 0.7293], PCT)

# ------------------------------------------------------------------ Ratios (company basis)
k = Sheet('KPIs', 'KEY RATIOS AS DISCLOSED (half-years not annualised)')
k.head('Ratio')
for n, v in [('Return on average AUM', [.0271, .0265, .0317, .0090, .0280]), ('Return on average equity', [.1812, .1500, .1563, .0435, .1364]),
             ('Portfolio yield', [.1971, .2164, .2070, .1080, .1183]), ('Interest income / average AUM', [.1733, .1879, .1826, .0953, .1064]),
             ('NII / average AUM', [.0975, .1141, .1218, .0626, .0748]), ('Operating expense / average AUM', [.0493, .0678, .0713, .0381, .0365]),
             ('Credit cost / average AUM', [.0326, .0314, .0304, .0205, .0086]), ('Cost to income', [.4199, .5060, .4973, .5412, .4501])]:
    k.row(None, n, v, PCT)
k.row(None, 'Debt to equity', [5.45, 3.36, 3.93, 3.47, 3.50], X)
k.row(None, 'Net asset value per share (Rs)', [40.65, 50.27, 58.82, 52.52, 67.76], RS)

# ------------------------------------------------------------------ Shareholding
h = Sheet('Shareholding', 'SHAREHOLDING BEFORE THE OFFER AND ESTIMATED AFTER (cap price)', 'Shares in crore', (42, 14, 14, 14, 14, 14))
h.head('Holder', ['Pre shares', 'Pre % (fully diluted)', 'Sold in OFS', 'Post shares', 'Post %'])
new = 1365 / 110
post = 80.3076694 + new
for n, sh, pc, amt in [('Antimatter Media (promoter)', 26.9752981, .3349, 0), ('Ananya Birla (promoter)', 21.3289439, .2648, 0), ('Neerja Birla (promoter group)', 0.21, .0026, 0),
                       ('Violicina Limited (Advent affiliate)', 22.5683915, .2802, 532.4), ('Multiples PE Fund III', 4.8747187, .0605, 115.0),
                       ('Multiples PE Gift Fund IV', 2.2474694, .0279, 53.0), ('Multiples PE Fund IV', 2.1028478, .0261, 49.6)]:
    r = h.r
    h.row(None, n, [sh, pc, amt / 110, f'=B{r}-D{r}', f'=E{r}/{post}'], RS)
    h.ws[f'C{r}'].number_format = PCT
    h.ws[f'F{r}'].number_format = PCT
h.note('OFS shares are the rupee amounts divided by the cap price. Vested ESOP options (0.25 crore) are excluded from the post-offer count.')

# ------------------------------------------------------------------ Peers
q = Sheet('Peers', 'LISTED PEERS (RHP, FY26; price of 2-Dec-2026)', 'As printed in the RHP', (36, 13, 13, 13, 13, 13, 13, 13))
q.head('Company', ['Price (Rs)', 'P/E', 'P/BV', 'RoNW', 'AUM Sep-26 (Rs cr)', 'GS3 Sep-26', 'CRAR Sep-26'])
for n, v in [('CreditAccess Grameen', [972.35, 20.07, 2.02, .1058, 30946, .0179, .2690]), ('Muthoot Microfin', [156.83, 15.45, 0.94, .0621, 15323, None, .2553]),
             ('Satin Creditcare', [242.87, 8.04, 0.94, .1229, 16589, None, .2789]), ('Svatantra (cap price, post issue)', [110, None, None, .1563, 25933, .0112, .2201])]:
    r = q.r
    q.row(None, n, v, RS)
    q.ws[f'E{r}'].number_format = q.ws[f'G{r}'].number_format = q.ws[f'H{r}'].number_format = PCT
    q.ws[f'F{r}'].number_format = INT

# ------------------------------------------------------------------ Industry and flags
i = Sheet('Industry and Flags', 'INDUSTRY VIEW (industry report in the RHP) AND POINTS TO CHECK', '', (34, 110))
i.head('Topic', ['Detail'])
for a_, b_ in [('MFI industry AUM', 'Rs 3,28,400 crore at Sep-26; projected CAGR 18-20% over FY26-29, NBFC-MFIs 20-22%'),
               ('Industry profitability', 'Industry RoA 0.74% and credit cost 5.1% in FY26; projected 2.59% and 3.6% in FY27'),
               ('Peer credit cost', 'MFI peers 2.25% FY24, 5.84% FY25, 4.29% FY26, 1.32% H1FY27'),
               ('Housing and LAP', 'Housing credit CAGR 11-13% and LAP 19-21% to FY29'),
               ('Assignment income', 'Upfront gain on direct assignment is a large part of pre-tax profit (38% of FY26 PBT)'),
               ('Concentration', 'Bihar and Uttar Pradesh are 36% of AUM; microfinance is 88% of AUM and largely unsecured'),
               ('Accounting basis', 'Amalgamation of Svatantra Holdings and Chaitanya (NCLT order 12-Mar-2026); comparatives restated; auditor emphasis of matter'),
               ('Audit remarks', 'Earlier auditors reported modifications under other legal requirements and CARO (FY24-FY26)'),
               ('Litigation', 'Company: 41 tax proceedings; total quantified against company Rs 10.1 crore. Three regulatory or statutory actions against directors'),
               ('Trademark', 'The company does not own the registration of its name and logo'),
               ('Related issue size', 'Offer cut from Rs 3,000 crore (DRHP) to Rs 2,115 crore (RHP)')]:
    i.row(None, a_, [b_])

# ------------------------------------------------------------------ Checks
z = Sheet('Checks', 'TIE-OUT TO RHP TOTALS (difference should be 0.0)')
z.head('Check')


def chk(label, sheet, key, rhp):
    z.row(None, label, [f"=ROUND('{sheet.ws.title}'!{c}{sheet.k[key]}-{v}/10,1)" for c, v in zip(COL, rhp)])


chk('Total income less fair value loss', p, 'ti', [24652.00, 34940.08, 41842.87, 18179.35, 28016.44])
chk('Finance costs', p, 'fc', [9670.73, 12406.27, 12460.36, 5762.89, 7850.43])
chk('Profit before tax', p, 'pbt', [4530.40, 5851.56, 8543.26, 2088.19, 8941.44])
chk('Profit after tax', p, 'pat', [3451.38, 4453.82, 6493.99, 1586.01, 6953.06])
chk('Total equity and liabilities', b, 'tle', [156816.78, 159338.30, 238373.83, 170864.98, 250720.01])
chk('Total assets', b, 'ta', [156816.78, 159338.30, 238373.83, 170864.98, 250720.01])
chk('Gross loans (stage table)', a, 'gl', [141870.18, 150210.48, 211412.73, 160739.87, 235748.57])
chk('Loan allowance', a, 'ecl', [6455.86, 6868.00, 6645.11, 6750.91, 7129.23])
chk('Net change in cash vs cash balances', c, 'net', [4110.71, -7129.93, 14161.86, -1509.88, -16368.83])

for ws in wb.worksheets:
    ws.freeze_panes = 'B4' if ws.title in ('Issue', 'Industry and Flags') else 'B5'
    ws.page_setup.orientation = 'landscape'
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0
wb.save(OUT)
print('saved')
