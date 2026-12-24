"""OnEMI Technology Solutions (Kissht) IPO data collection, as of the offer (May 2026).
Source: Prospectus dated 5-May-2026, restated consolidated. Money is typed in Rs million as printed
and written in Rs crore (/10). Lists are typed in the Prospectus order (9M FY26, FY25, FY24, FY23)
and re-ordered by R() to FY23..9M FY26."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'OnEMI Technology Solutions - IPO Data Collection.xlsx')
wb = Workbook()
wb.remove(wb.active)
HDR = PatternFill('solid', fgColor='1F3864')
SEC = PatternFill('solid', fgColor='D9E1F2')
NUM = '#,##0.0;(#,##0.0);-'
INT = '#,##0;(#,##0);-'
PCT = '0.00%;(0.00%);-'
RS = '#,##0.00'
X = '0.00"x"'
PER = ['FY23', 'FY24', 'FY25', '9M FY26']
COL = 'BCDE'
N = None


def R(s):
    """'9MFY26 FY25 FY24 FY23' string (Prospectus order) -> list in FY23..9M order."""
    v = []
    for t in s.split():
        neg = t.startswith('(')
        t = t.strip('()').replace(',', '')
        x = 0.0 if t == '-' else float(t)
        v.append(-x if neg else x)
    assert len(v) == 4, s
    return v[::-1]


def P4(s):
    return [x / 100 for x in R(s)]


def F(**kw):
    return Font(name='Arial', size=kw.pop('size', 9), **kw)


class Sheet:
    def __init__(self, name, title, unit='Rs crore unless stated', widths=(62, 14, 14, 14, 14, 14, 14, 14, 14, 14)):
        self.ws = wb.create_sheet(name)
        self.n = "'%s'" % name
        self.ws.sheet_view.showGridLines = False
        for i, w in enumerate(widths):
            self.ws.column_dimensions['ABCDEFGHIJ'[i]].width = w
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

    def sec(self, label, n=5):
        for i in range(1, n + 1):
            self.ws.cell(self.r, i).fill = SEC
        self.ws.cell(self.r, 1, label).font = F(bold=True)
        self.r += 1

    def row(self, key, label, vals, fmt=NUM, mn=False, bold=False):
        self.ws.cell(self.r, 1, label).font = F(bold=bold)
        self.ws.cell(self.r, 1).alignment = Alignment(wrap_text=len(label) > 70, vertical='top')
        for i, v in enumerate(vals):
            if v is None:
                continue
            c = self.ws.cell(self.r, i + 2)
            if mn and isinstance(v, (int, float)):
                v = v / 10
            c.value = v
            c.number_format = fmt
            isf = isinstance(v, str) and v.startswith('=')
            c.alignment = Alignment(wrap_text=isinstance(v, str) and not isf and len(v) > 14, vertical='top')
            c.font = F(bold=bold, color='000000' if isf else '0000FF')
        if key:
            self.k[key] = self.r
        self.r += 1

    def m(self, key, label, s, bold=False):
        self.row(key, label, R(s), NUM, True, bold)

    def fx(self, key, label, f, fmt=NUM, bold=False):
        self.row(key, label, [f.format(c=c, **self.k) for c in COL], fmt, False, bold)

    def note(self, text):
        c = self.ws.cell(self.r, 1, text)
        c.font = F(italic=True, color='595959')
        self.r += 1

    def gap(self):
        self.r += 1


iv = Sheet('Issue & Valuation', 'OnEMI Technology Solutions (Kissht) - offer and valuation', 'Rs crore unless stated; as of the offer, May 2026')
pl = Sheet('PL', 'Restated consolidated profit and loss', 'Rs crore. 9M FY26 = nine months to 31-Dec-2025, not annualised')
bs = Sheet('BS', 'Restated consolidated balance sheet')
cf = Sheet('Cash Flow', 'Restated consolidated cash flow')
rt = Sheet('Ratios', 'Ratios', 'Computed from PL, BS and Loan Book. 9M flows are annualised (x 4/3) in ratios on average balances')
lb = Sheet('Loan Book', 'AUM, disbursement and franchise')
aq = Sheet('Asset Quality', 'On-book stages, provisions, write-offs and guarantee cost')
fc = Sheet('Funding & Capital', 'Borrowings, capital adequacy (subsidiary Si Creva) and liquidity')
op = Sheet('Operations', 'Operating metrics')
sh = Sheet('Shareholding', 'Shareholding, offer for sale, board', 'Shares in numbers', (56, 18, 16, 18, 18, 16))
pe = Sheet('Peers', 'Listed peers as given in the Prospectus', 'Price of 24-Apr-2026; FY25 numbers', (40, 12, 16, 12, 12, 12, 10, 10, 10, 10))
ind = Sheet('Industry & Flags', 'Industry data and points to check', 'From the industry report quoted in the Prospectus, and our own notes', (120, 18))
ck = Sheet('Checks', 'Ties to Prospectus totals (every difference should be zero)')

# ---------------- PL
pl.head('Rs crore')
pl.sec('Income')
pl.m('il', 'Interest on loans (incl. processing fees)', '9160.82 9943.06 12110.14 6749.03')
pl.m('ss', 'Sourcing and servicing fees (off-book loans)', '4138.49 2381.90 1639.63 773.88')
pl.m('mk', 'Marketing and commission income', '56.05 70.83 61.10 701.53')
pl.m('ins', 'Insurance commission and rewards', '599.00 34.42 100.03 -')
pl.m('of', 'Other fees and charges (late and foreclosure)', '1644.64 944.44 2833.56 1620.13')
pl.fx('rev', 'Revenue from operations', '=SUM({c}{il}:{c}{of})', bold=True)
pl.m('int_b', 'Interest on bank deposits (other income)', '139.77 111.28 248.36 151.33')
pl.m('dg', 'Profit on derecognition of loan assets (other income)', '89.70 20.30 - -')
pl.m('oo', 'Other income - balance', '10.81 20.65 10.20 19.15')
pl.fx('oi', 'Other income', '={c}{int_b}+{c}{dg}+{c}{oo}')
pl.fx('ti', 'Total income', '={c}{rev}+{c}{oi}', bold=True)
pl.sec('Expenses')
pl.m('fin', 'Finance costs', '2057.45 1644.02 686.39 559.02')
pl.m('emp', 'Employee benefits expense', '1873.24 1932.36 1807.56 1157.72')
pl.m('dep', 'Depreciation and amortisation', '162.66 227.02 228.78 178.56')
pl.m('oth', 'Other expenses (incl. ECL on off-book exposure)', '5635.26 4292.50 5394.37 4887.22')
pl.m('imp', 'Impairment on financial instruments (on-book)', '3446.25 3268.34 6211.51 2993.00')
pl.fx('te', 'Total expenses', '={c}{fin}+{c}{emp}+{c}{dep}+{c}{oth}+{c}{imp}', bold=True)
pl.fx('pbt', 'Profit before tax', '={c}{ti}-{c}{te}', bold=True)
pl.m('ctx', 'Current tax', '940.90 379.37 938.52 531.40')
pl.m('etx', 'Tax of earlier years', '0.95 17.92 21.38 (99.25)')
pl.m('dtx', 'Deferred tax', '(270.12) 159.14 (258.39) (469.29)')
pl.fx('pat', 'Profit after tax', '={c}{pbt}-{c}{ctx}-{c}{etx}-{c}{dtx}', bold=True)
pl.m('oci', 'Other comprehensive income', '(4.35) (9.20) (1.33) (2.86)')
pl.row('eps', 'Basic EPS (Rs; equity shares only, before CCPS conversion)', R('36.98 33.09 41.27 6.26'), RS)
pl.row('epsd', 'Diluted EPS (Rs)', R('15.16 12.79 15.54 2.50'), RS)
pl.gap()
pl.sec('Total credit cost (on-book impairment + guarantee ECL on off-book)')
pl.m('offecl', 'Expected credit loss on off-balance sheet exposure (inside other expenses)', '1271.51 619.22 740.49 1940.27')
pl.fx('tcc', 'Total credit cost', '={c}{imp}+{c}{offecl}', bold=True)
pl.fx('opx', 'Operating expenses excl. guarantee ECL (staff + other + depreciation)', '={c}{emp}+{c}{dep}+{c}{oth}-{c}{offecl}', bold=True)
pl.sec('Impairment - break-up (note 26)')
pl.m('i1', 'ECL on standard assets', '380.51 (1652.04) 2603.50 443.57')
pl.m('i2', 'ECL on non-performing assets', '112.50 540.56 114.62 (36.09)')
pl.m('i3', 'Financial assets written off', '2953.24 4379.82 3493.39 2585.52')
pl.sec('Finance cost - break-up (note 27)')
pl.m('f1', 'Interest on debt securities', '843.76 555.97 202.40 171.03')
pl.m('f2', 'Interest on other borrowings', '884.25 785.90 332.36 255.09')
pl.m('f3', 'Interest on statutory dues', '0.16 4.56 2.32 1.93')
pl.m('f4', 'Other finance cost', '287.33 240.25 91.98 87.41')
pl.m('f5', 'Interest on lease liability', '41.95 57.34 57.33 43.56')
pl.sec('Employee cost includes')
pl.m('esop', 'Share based payments (ESOP)', '231.82 377.18 580.45 360.93')
pl.sec('Other expenses - break-up (note 29)')
oe = [('Branding and marketing', '1763.64 957.74 1076.49 576.07'), ('Outsourcing and back office (collections, calling)', '1402.64 1501.45 2205.42 1327.07'),
      ('ECL on off-balance sheet exposure', '1271.51 619.22 740.49 1940.27'), ('Server and communication', '368.36 440.97 461.03 175.47'),
      ('CIBIL and other verification', '337.08 248.50 210.45 134.33'), ('Legal and professional', '119.28 81.67 47.65 86.92'),
      ('Bank and payment gateway charges', '92.97 100.74 130.79 141.06'), ('Repair and maintenance', '46.06 76.14 100.63 51.24'),
      ('Rent', '36.07 27.14 16.06 32.21'), ('Travelling', '25.56 16.86 18.78 12.73'), ('Rates and taxes', '25.54 57.56 79.15 10.36'),
      ('Business support services', '21.95 64.76 113.31 257.84'), ('CSR', '21.26 26.37 4.20 1.51'), ('Electricity', '12.98 12.93 8.89 24.11'),
      ("Directors' sitting fees", '9.61 7.79 9.00 -'), ("Auditors' remuneration", '4.00 5.11 4.70 4.04'),
      ('Customer incentive', '- - 69.67 1.28'), ('Impairment on trade receivables', '2.70 8.18 20.79 -'),
      ('Foreign currency loss and loss on sale of assets', '1.45 0.70 0.52 1.20'), ('Office and miscellaneous', '72.60 38.67 76.35 109.51')]
for i, (lab, s) in enumerate(oe):
    pl.m('o%d' % i, lab, s)

# ---------------- BS
bs.head('Rs crore (as at period end)')
bs.sec('Assets')
bs.m('cash', 'Cash and cash equivalents', '1894.51 1327.23 2850.37 5699.68')
bs.m('bank', 'Other bank balances', '553.90 117.70 331.43 913.11')
bs.m('inv', 'Investments', '855.51 - - -')
bs.m('rec', 'Trade receivables', '1413.98 700.77 1624.36 657.79')
bs.m('lnc', 'Loans (net) - non-current', '4024.87 2808.02 870.78 10.72')
bs.m('lc', 'Loans (net) - current', '22765.30 18769.42 9601.75 2933.45')
bs.m('ofa1', 'Other financial assets - non-current', '1128.42 884.82 730.62 318.75')
bs.m('ofa2', 'Other financial assets - current', '651.87 581.78 63.61 498.95')
bs.m('dta', 'Deferred tax assets (net)', '1398.88 1127.30 1283.35 1024.53')
bs.m('ppe', 'Property, plant and equipment', '65.29 62.56 73.82 89.82')
bs.m('rou', 'Right-of-use assets', '421.87 454.23 482.97 526.44')
bs.m('iaud', 'Intangible assets under development', '95.03 47.79 1.50 -')
bs.m('ia', 'Other intangible assets', '10.73 13.16 15.58 46.38')
bs.m('onca', 'Other non-current assets', '150.88 - - -')
bs.m('oca', 'Other current assets', '256.74 116.26 35.11 32.38')
bs.fx('ta', 'Total assets', '=SUM({c}{cash}:{c}{oca})', bold=True)
bs.sec('Equity and liabilities')
bs.m('sc', 'Equity share capital', '54.10 53.63 47.80 47.80')
bs.m('ccps', 'Instruments entirely equity in nature (CCPS)', '66.05 53.16 52.93 52.81')
bs.m('ore', 'Other equity', '12423.23 9953.15 7944.96 5561.73')
bs.fx('eq', 'Total equity', '={c}{sc}+{c}{ccps}+{c}{ore}', bold=True)
bs.m('dnc', 'Debt securities - non-current', '3323.25 2016.63 1188.99 -')
bs.m('bnc', 'Other borrowings - non-current', '396.82 676.46 498.81 198.40')
bs.m('dc', 'Debt securities - current', '8684.71 3117.52 2069.12 576.14')
bs.m('bc', 'Other borrowings - current', '8070.39 9265.20 4086.04 3104.32')
bs.fx('bor', 'Total borrowings', '={c}{dnc}+{c}{bnc}+{c}{dc}+{c}{bc}', bold=True)
bs.m('ll1', 'Lease liabilities - non-current', '283.89 325.91 362.22 415.55')
bs.m('ll2', 'Lease liabilities - current', '174.74 161.81 155.36 140.61')
bs.m('tp1', 'Trade payables - MSME', '295.71 78.68 33.60 11.38')
bs.m('tp2', 'Trade payables - others', '459.36 443.30 284.78 238.11')
bs.m('ofl1', 'Other financial liabilities - non-current', '- 0.05 0.05 0.05')
bs.m('ofl2', 'Other financial liabilities - current (incl. guarantee provision)', '1081.79 497.86 717.83 2140.45')
bs.m('pr1', 'Provisions - non-current', '108.53 78.83 51.94 25.68')
bs.m('pr2', 'Provisions - current', '21.07 16.02 11.09 4.01')
bs.m('itl', 'Current tax liabilities', '81.51 80.75 127.64 59.91')
bs.m('ocl', 'Other current liabilities', '162.63 192.08 332.09 175.05')
bs.fx('tl', 'Total liabilities', '={c}{bor}+SUM({c}{ll1}:{c}{ocl})', bold=True)
bs.fx('tle', 'Total equity and liabilities', '={c}{eq}+{c}{tl}', bold=True)
bs.gap()
bs.sec('Memo: guarantee-related balances')
bs.m('gprov', 'Provision on off-balance sheet exposure', '428.57 304.17 295.18 1638.14')
bs.m('payg', 'Other payables (Dec-25: mainly first loss guarantee payable)', '496.52 163.75 422.65 502.31')

# ---------------- Cash flow
cf.head('Rs crore')
cf.m('pbt', 'Profit before tax', '2664.42 2162.64 2674.41 239.53')
cf.m('opb', 'Operating profit before working capital changes', '(630.02) (2354.82) (3427.75) (927.53)')
cf.m('dloan', '(Increase) in loans', '(9112.76) (14751.06) (13415.98) (3627.62)')
cf.m('irec', 'Interest received', '9614.61 10320.87 11786.25 6366.12')
cf.m('tax', 'Income taxes paid', '(941.09) (444.18) (892.17) (449.20)')
cf.m('cfo', 'Cash flow from operating activities', '(1377.63) (6614.26) (6374.33) 1114.78', bold=True)
cf.m('cfi', 'Cash flow from investing activities', '(1458.75) (332.28) 404.22 (724.53)', bold=True)
cf.m('iss', 'Proceeds from issue of shares', '183.22 0.05 0.12 2559.06')
cf.m('debt', 'Debt securities (net)', '6855.14 1980.46 2693.95 (583.90)')
cf.m('obor', 'Other borrowings (net)', '(1491.94) 5376.07 1270.63 3092.08')
cf.m('cff', 'Cash flow from financing activities (after finance cost and leases)', '3403.66 5423.40 3120.81 4435.90', bold=True)
cf.fx('net', 'Net change in cash', '={c}{cfo}+{c}{cfi}+{c}{cff}', bold=True)
cf.m('op_', 'Opening cash', '1327.23 2850.37 5699.68 873.53')
cf.fx('cl', 'Closing cash', '={c}{op_}+{c}{net}', bold=True)

# ---------------- Loan book
lb.head('Rs crore')
lb.sec('AUM (on-book plus off-book)')
lb.m('pl_', 'AUM - personal loans', '56122.85 40111.24 26035.89 12679.28')
lb.m('lap', 'AUM - loan against property (from Q4 FY24)', '3434.68 755.14 6.86 -')
lb.fx('aum', 'Total AUM', '={c}{pl_}+{c}{lap}', bold=True)
lb.fx('laps', 'LAP share of AUM', '={c}{lap}/{c}{aum}', PCT)
lb.m('onb', 'On-book loans (net of EIR adjustment)', '30451.33 24745.58 14752.15 4505.67')
lb.m('off', 'Off-book AUM (100-0, co-lending, direct assignment)', '29106.20 16120.80 11290.60 8173.61')
lb.fx('offs', 'Off-book share of AUM', '={c}{off}/{c}{aum}', PCT)
lb.sec('Off-book AUM by partner (names not disclosed)')
for i, s in enumerate(['11342.26 5306.98 - -', '7390.73 4872.63 424.48 32.82', '8517.67 4758.69 2546.67 985.51',
                       '528.26 963.80 8280.29 7155.28', '891.03 115.07 34.44 -', '436.17 103.20 - -', '0.08 0.43 4.72 -'], 1):
    lb.m('p%d' % i, 'Partner %d' % i, s)
lb.sec('AUM by region')
for k, lab, s in [('rs', 'South', '20842.99 13448.80 7212.18 3080.79'), ('rw', 'West', '15767.59 11881.58 8255.97 4515.26'),
                  ('rn', 'North', '11932.73 7850.10 5445.48 2613.33'), ('re', 'East', '7868.13 5485.48 3648.90 1622.95'),
                  ('rc', 'Central (MP, Chhattisgarh)', '3146.08 2200.42 1480.22 846.95')]:
    lb.m(k, lab, s)
lb.sec('Disbursement and customers')
lb.m('dis', 'Disbursement (on-book + off-book)', '88559.52 98577.52 185311.35 117575.94', True)
lb.row('ats', 'Average ticket size, overall (Rs)', R('25556.79 31808.05 14720.83 7172.16'), INT)
lb.row('atsp', 'Average ticket size, personal loan (Rs)', R('24767.96 31573.28 14720.30 7172.16'), INT)
lb.row('atsl', 'Average ticket size, LAP (Rs)', R('478378 482653 627273 -'), INT)
lb.row('ten', 'Average contractual tenure (months)', [N, 2.92, 9.65, 13.54], RS)
lb.row('rtn', 'Residual tenure of AUM (months)', [N, 7.07, 14.90, N], RS)
lb.row('rep', 'AUM from repeat customers', P4('50.62 73.30 84.73 87.44'), PCT)

# ---------------- Asset quality
aq.head('Rs crore')
aq.sec('On-book loans by stage (exposure net of EIR adjustment)')
aq.m('s1', 'Gross Stage 1', '28381.14 23156.96 13177.92 3622.61')
aq.m('s2', 'Gross Stage 2', '1186.53 872.37 1457.40 880.84')
aq.m('s3', 'Gross Stage 3 (90+ DPD)', '883.66 716.25 116.83 2.22')
aq.fx('gl', 'Gross loans', '={c}{s1}+{c}{s2}+{c}{s3}', bold=True)
aq.m('e1', 'ECL - Stage 1', '792.29 646.90 1731.95 743.29')
aq.m('e2', 'ECL - Stage 2', '741.63 516.15 1082.55 815.99')
aq.m('e3', 'ECL - Stage 3', '767.71 655.20 116.83 2.22')
aq.m('ov', 'Management overlay (on top of model ECL)', '1359.53 1349.89 1348.29 -')
aq.fx('ecl', 'Total allowance', '={c}{e1}+{c}{e2}+{c}{e3}+{c}{ov}', bold=True)
aq.fx('g3', 'Gross Stage 3 ratio', '={c}{s3}/{c}{gl}', PCT, True)
aq.fx('n3', 'Net Stage 3 ratio (RHP basis: over gross loans)', '=({c}{s3}-{c}{e3})/{c}{gl}', PCT, True)
aq.fx('pcr', 'Stage 3 coverage', '={c}{e3}/{c}{s3}', PCT)
aq.fx('g2', 'Gross Stage 2 ratio', '={c}{s2}/{c}{gl}', PCT)
aq.fx('cov12', 'Stage 1+2 ECL (incl. overlay) / Stage 1+2 loans', '=({c}{e1}+{c}{e2}+{c}{ov})/({c}{s1}+{c}{s2})', PCT)
aq.fx('ecls', 'Total allowance to gross loans', '={c}{ecl}/{c}{gl}', PCT)
aq.sec('Losses')
aq.m('wo', 'Loans written off (P&L charge)', '2953.24 4379.82 3493.39 2585.52')
aq.m('wom', 'Loans written off (stage movement table, note 41)', '14605.27 4271.16 3493.39 2585.18')
aq.row('bounce', 'Bounce rate (standard pool)', P4('13.63 14.98 18.96 20.11'), PCT)
aq.row('ce30', '30 DPD collection efficiency (9M FY26)', [N, N, N, 0.9695], PCT)
aq.row('ce90', '90 DPD collection efficiency (9M FY26)', [N, N, N, 0.9764], PCT)
aq.note('Vintage curves are not tabulated in the Prospectus text. The 9M FY26 movement table write-off does not match the P&L charge: see Industry & Flags.')

# ---------------- Funding and capital
fc.head('Rs crore')
fc.sec('Borrowings by instrument (current maturities included)')
fc.m('ncd', 'Non-convertible debentures', '11266.15 5134.15 3258.11 576.14')
fc.m('cp', 'Commercial paper', '741.81 - - -')
fc.m('tlb', 'Term loans from banks', '2637.84 1552.25 1078.00 781.83')
fc.m('wcdl', 'Working capital demand loan', '300.86 301.49 151.34 -')
fc.m('od', 'Overdraft', '- 88.93 - -')
fc.m('tlf', 'Term loans from financial institutions', '3044.69 4996.56 3295.17 2520.89')
fc.m('ptc', 'Securitisation liabilities (PTC)', '2483.82 3002.43 60.34 -')
fc.fx('tot', 'Total borrowings', '=SUM({c}{ncd}:{c}{ptc})', bold=True)
fc.fx('ncds', 'NCD share', '={c}{ncd}/{c}{tot}', PCT)
fc.m('undr', 'Undrawn bank lines', '2350.65 61.72 460.00 150.00')
fc.row('coc', 'Average cost of borrowing as disclosed (9M annualised)', P4('15.43 14.35 11.71 21.26'), PCT)
fc.row('lr', 'Average lending rate on on-book loans (excl. processing fees)', P4('30.73 31.92 24.23 29.46'), PCT)
fc.row('nim', 'Net interest margin as disclosed (excl. processing fees)', P4('21.19 23.78 16.81 18.61'), PCT)
fc.sec('Capital adequacy of Si Creva; minimum 15%, Tier I 10%')
fc.m('t1', 'Tier I capital', '8670.02 6217.20 4403.94 2458.61')
fc.m('t2', 'Tier II capital', '256.03 - 192.82 154.58')
fc.m('rwa', 'Risk weighted assets', '33439.70 24689.73 17838.83 12366.20')
fc.fx('crar', 'CRAR', '=({c}{t1}+{c}{t2})/{c}{rwa}', PCT, True)
fc.fx('tier1', 'Tier I', '={c}{t1}/{c}{rwa}', PCT)
fc.row('slev', 'Si Creva borrowings / net worth', R('1.82 1.86 1.35 1.26'), X)
fc.gap()
fc.head('Borrowings at 31-Mar-2026', ['Sanctioned', 'Outstanding'])
for k, lab, a, b in [('x1', 'Debentures', 18110.00, 12904.35), ('x2', 'Term loans - banks', 6666.95, 4564.44),
                     ('x3', 'Working capital demand loan', 300.00, 151.40), ('x4', 'Term loans - financial institutions', 6333.00, 4200.52),
                     ('x5', 'Securitisation liabilities', 6882.46, 1978.24), ('x6', 'Commercial paper', 150.00, 145.08)]:
    fc.row(k, lab, [a / 10, b / 10])
fc.row('xt', 'Total', ['=SUM(B%d:B%d)' % (fc.k['x1'], fc.k['x6']), '=SUM(C%d:C%d)' % (fc.k['x1'], fc.k['x6'])], bold=True)
fc.note('Rates at Mar-26: NCD coupons 10.00-13.80%, term loans 10.15-14.25%, PTC 11.70-12.35%, CP 10.50%, WCDL 10.85-11.10%.')
fc.note('Si Creva ratings: CRISIL A-/Stable/A1 (Feb-26), India Ratings A-/Stable/A1 (Nov-25), Acuite A-/Stable/A1 (Aug-25). The company guarantees Rs 1,734 cr of its debt.')
fc.note('47 lenders at Dec-25; largest 12.06% of borrowings. Contractual outflow of borrowings within 12 months at Dec-25: about Rs 1,802 cr of Rs 2,281 cr (incl. interest).')

# ---------------- Ratios
rt.head('Ratio')
L, B, P, A, Q, C = lb.k, bs.k, pl.k, aq.k, lb.n, fc.k
rt.sec('Growth (year on year; 9M FY26 is Dec-25 over Mar-25 for balances, not annualised)')


def growth(label, sheet, row, flow=False):
    rt.row(None, label, [N, f"={sheet}!C{row}/{sheet}!B{row}-1", f"={sheet}!D{row}/{sheet}!C{row}-1",
                         N if flow else f"={sheet}!E{row}/{sheet}!D{row}-1"], PCT)


growth('AUM', Q, L['aum'])
growth('On-book loans', Q, L['onb'])
growth('Disbursement', Q, L['dis'], True)
growth('Total income', pl.n, P['ti'], True)
growth('Profit after tax', pl.n, P['pat'], True)
growth('Total equity', bs.n, B['eq'])


def avg(label, num, den_sheet, den_row, fmt=PCT):
    """Average-balance ratio; 9M numerator annualised."""
    vals = [N]
    for c, o, ann in [('C', 'B', ''), ('D', 'C', ''), ('E', 'D', '*4/3')]:
        vals.append(f"=({num.format(c=c)}){ann}/(({den_sheet}!{o}{den_row}+{den_sheet}!{c}{den_row})/2)")
    rt.row(None, label, vals, fmt)


def pln(k):
    return pl.n + '!{c}%d' % P[k]


rt.sec('On average AUM')
avg('Total income / average AUM', pln('ti'), Q, L['aum'])
avg('Finance cost / average AUM', pln('fin'), Q, L['aum'])
avg('Net total income / average AUM', pln('ti') + '-' + pln('fin'), Q, L['aum'])
avg('Operating expenses (excl. guarantee ECL) / average AUM', pln('opx'), Q, L['aum'])
avg('Total credit cost / average AUM', pln('tcc'), Q, L['aum'])
avg('Profit before tax / average AUM', pln('pbt'), Q, L['aum'])
avg('Profit after tax / average AUM', pln('pat'), Q, L['aum'])
rt.sec('On-book and off-book')
avg('Interest on loans / average on-book loans', pln('il'), Q, L['onb'])
avg('Sourcing and servicing fees / average off-book AUM', pln('ss'), Q, L['off'])
avg('Cost of borrowings (finance cost / average borrowings)', pln('fin'), bs.n, B['bor'])
avg('On-book impairment / average on-book loans', pln('imp'), Q, L['onb'])
avg('Guarantee ECL / average off-book AUM', pln('offecl'), Q, L['off'])
rt.note('FY24 and FY23 ratios on averages are inflated: loans then ran for about 3 months and year-end balances understate the average book (the company uses monthly averages).')
rt.sec('On balance sheet')
avg('Return on average total assets', pln('pat'), bs.n, B['ta'])
avg('Return on average equity', pln('pat'), bs.n, B['eq'])
rt.sec('Efficiency and leverage')
rt.row('ci', 'Cost / net total income (opex excl. guarantee ECL)', [f"=PL!{c}{P['opx']}/(PL!{c}{P['ti']}-PL!{c}{P['fin']})" for c in COL], PCT)
rt.row('cc_nti', 'Total credit cost / net total income', [f"=PL!{c}{P['tcc']}/(PL!{c}{P['ti']}-PL!{c}{P['fin']})" for c in COL], PCT)
rt.row('lev', 'Borrowings / equity', [f"=BS!{c}{B['bor']}/BS!{c}{B['eq']}" for c in COL], X)
rt.row('ae', 'Total assets / equity', [f"=BS!{c}{B['ta']}/BS!{c}{B['eq']}" for c in COL], X)
rt.row('etr', 'Effective tax rate', [f"=(PL!{c}{P['ctx']}+PL!{c}{P['etx']}+PL!{c}{P['dtx']})/PL!{c}{P['pbt']}" for c in COL], PCT)
rt.sec('As disclosed by the company (their definitions)')
rt.row('droa', 'Return on assets', P4('8.48 7.14 12.85 3.25'), PCT)
rt.row('droe', 'Return on equity', P4('23.51 17.74 28.78 6.93'), PCT)
rt.row('dci', 'Cost to income', P4('55.66 54.30 45.54 65.82'), PCT)
rt.note('Company 9M RoA and RoE are annualised by simple extrapolation.')

# ---------------- Operations
op.head('Metric')
op.row('reg', 'Registered users (million)', R('63.73 53.23 43.13 31.39'), RS)
op.row('cus', 'Customers served, cumulative (million)', R('11.17 9.16 8.16 6.41'), RS)
op.row('age', 'Average customer age (years)', R('32 32 31 30'), INT)
op.row('br', 'LAP branches', R('82 62 2 -'), INT)
op.row('emp', 'Permanent employees', [570, 676, N, 1958], INT)
op.row('mer', 'Active merchants (9M FY26)', [N, N, N, 52396], INT)
op.row('an', 'Approval rate, new applicants', [N, N, N, 0.1120], PCT)
op.row('ar', 'Approval rate, repeat customers', [N, N, N, 0.7354], PCT)
op.row('tc', 'Tele-callers', [N, N, N, 1074], INT)
op.row('lpn', 'Off-book lending partners', [N, N, N, 7], INT)
op.row('gwp', 'Health insurance gross premium (Rs cr)', [x / 10 for x in R('891.49 66.86 140.60 449.74')], NUM)
op.row('pol', 'Health insurance policies sold', R('1454569 260922 507905 895096'), INT)

# ---------------- Shareholding
sh.head('Holder (pre-offer, fully diluted incl. vested ESOPs)', ['Pre-offer shares', '% pre (diluted)', 'OFS shares', 'Cost per share (Rs)', 'Post-offer shares'])
hold = [('Ranvir Singh (promoter)', 24291232, N, 23.85), ('Krishnan Vishwanathan (promoter)', 17493894, N, 5.47),
        ('Ammar Sdn Bhd', 15688260, 1156317, 124.44), ('Vertex Ventures SEA Fund III', 10500809, 792308, 79.51),
        ('Vertex Growth Fund', 9412960, 456831, 124.44), ('Vertex Growth Fund II', 9412960, 456831, 124.44),
        ('Ventureast Proactive Fund II', 7998270, 589519, 53.87), ('Endiya Seed Co-creation Fund', 7263560, 535367, 36.23),
        ('Sistema Asia Fund', 6806240, N, N), ('VenturEast Proactive Fund LLC', 3588890, 264522, 15.73),
        ('Abhijit Bhandari', 1572901, N, N), ('AION Advisory Services LLP', 860227, 138758, 124.44),
        ('Ventureast Proactive Fund', 652710, 48108, 15.73), ('VenturEast SEDCO Proactive Fund LLC', 1227, 1227, 15.75)]
TOTAL_DIL = 129366300
hold.append(('Others (incl. vested ESOPs)', TOTAL_DIL - sum(h[1] for h in hold), N, N))
first = sh.r
last = first + len(hold) - 1
for name, n, o, c in hold:
    sh.row(None, name, [n, f'=B{sh.r}/B${last + 1}', o, c, f'=B{sh.r}-N(D{sh.r})'], INT)
    sh.ws.cell(sh.r - 1, 3).number_format = PCT
    sh.ws.cell(sh.r - 1, 5).number_format = RS
sh.row('tot', 'Total before fresh issue', [f'=SUM(B{first}:B{last})', f'=SUM(C{first}:C{last})', f'=SUM(D{first}:D{last})', N, f'=SUM(F{first}:F{last})'], INT, bold=True)
sh.ws.cell(sh.r - 1, 3).number_format = PCT
sh.row('fresh_sh', 'Fresh issue shares', [N, N, N, N, 49707602], INT)
sh.row('post_dil', 'Post-offer, fully diluted', [N, N, N, N, f"=F{sh.k['tot']}+F{sh.r - 1}+D{sh.k['tot']}"], INT, bold=True)
sh.note('Paid-up shares: 11,87,75,420 before the offer (after CCPS conversion of Feb-26); 16,84,83,022 after. Vested ESOPs: 1,05,90,880.')
sh.note('Promoters: 32.30% pre-offer, 23.33% post-offer (diluted). Promoters are not selling.')
sh.gap()
sh.head('Board', ['Role'])
for n, role in [('Ranvir Singh', 'Chairman, CEO and Executive Director (IIT Bombay, IIM Bangalore; ex McKinsey)'),
                ('Krishnan Vishwanathan', 'CFO and Executive Director (IIT Delhi, Yale MBA; ex McKinsey)'),
                ('Piyush Kharbanda', 'Nominee Director (Vertex Ventures)'), ('Sangeeta Tanwani', 'Independent Director'),
                ('Alok Bansal', 'Independent Director'), ('Yogesh Chadha', 'Independent Director (also on Si Creva board)'),
                ('Shraddha Patangia', 'Company Secretary and Compliance Officer'), ('Neha Shivran', 'Senior management'),
                ('Sandeep Kadam', 'Senior management')]:
    sh.row(None, n, [role])
    sh.ws.merge_cells(start_row=sh.r - 1, start_column=2, end_row=sh.r - 1, end_column=6)

# ---------------- Peers
pe.head('Company', ['Price (Rs)', 'Total income FY25 (Rs cr)', 'Diluted EPS FY25', 'NAV/share Mar-25', 'P/E (x)', 'P/B (x)', 'RoE FY25'])
for name, v in [('Bajaj Finance', [921.55, 69724.8, 26.82, 155.60, 34.36, 5.92, .1919]),
                ('Cholamandalam Investment', [1568.20, 26152.8, 50.60, 281.45, 30.99, 5.57, .1971]),
                ('HDB Financial Services', [674.75, 16300.3, 27.32, 198.80, 24.70, 3.39, .1472]),
                ('SBI Cards', [670.30, 18637.2, 20.14, 144.86, 33.28, 4.63, .1482]),
                ('OnEMI at Rs 171 (as printed in the Prospectus)', [171.00, 1352.7, 12.79, 187.58, 13.37, 0.91, .1774])]:
    pe.row(None, name, v)
    for col, fmt in zip(range(2, 9), [RS, NUM, RS, RS, X, X, PCT]):
        pe.ws.cell(pe.r - 1, col).number_format = fmt
pe.row(None, 'Peer average (Prospectus)', [N, N, N, N, 30.83, 4.88], X)
pe.note('OnEMI P/B of 0.91x uses a per-share value that leaves out the preference shares later converted. Use the P/BV on the Issue & Valuation tab.')
pe.gap()
pe.head('Operating comparison, 9M FY26', ['AUM (Rs cr)', 'Gross NPA', 'Net NPA', 'PCR', 'CRAR', 'Borrowings / equity', 'RoE 9M', 'Cost / income'])
for name, v in [('OnEMI', [5955.8, .0290, .0038, .8688, .2669, 1.63, .2351, .5566]),
                ('Bajaj Finance', [353765.0, .0156, .0061, .6100, .2145, 3.13, .1861, .3370]),
                ('Cholamandalam', [210722.0, .0463, .0313, .3344, .1916, 7.17, .1860, .3880]),
                ('HDB Financial', [114853.0, .0281, .0125, .5559, .2181, 4.91, N, .4090]),
                ('SBI Cards', [N, .0286, .0128, .5606, .2436, 3.00, .1420, .5470])]:
    pe.row(None, name, v)
    for col, fmt in zip(range(2, 10), [INT, PCT, PCT, PCT, PCT, X, PCT, PCT]):
        pe.ws.cell(pe.r - 1, col).number_format = fmt
pe.note('Prospectus states there is no direct listed peer. Peer figures are standalone; definitions differ.')

# ---------------- Issue and valuation
iv.head('Offer terms', ['Value', 'Source'])


def kv(key, label, val, fmt=None, src=''):
    iv.row(key, label, [val, src], fmt or 'General')
    if fmt:
        iv.ws.cell(iv.r - 1, 3).number_format = 'General'


kv('fv', 'Face value (Rs)', 1, INT, 'Prospectus')
kv('floor', 'Price band - floor (Rs)', 162, INT, 'Prospectus')
kv('cap', 'Price band - cap, and offer price (Rs)', 171, INT, 'Prospectus; allotment ad')
kv('lot', 'Lot size (shares)', 87, INT, 'Press')
kv('dates', 'Bid dates', '30 April - 5 May 2026', None, 'Press')
kv('list', 'Listing', '8 May 2026, BSE and NSE', None, 'Press')
kv('anchor', 'Anchor allocation (Rs cr)', 278, NUM, 'Press')
kv('fresh', 'Fresh issue (Rs cr)', 850, NUM, 'Prospectus')
kv('ofs', 'Offer for sale (shares)', f"={sh.n}!D{sh.k['tot']}", INT, 'Prospectus')
kv('new', 'New shares issued', f"={sh.n}!F{sh.k['fresh_sh']}", INT, 'Prospectus')
kv('pre', 'Pre-offer paid-up shares', 118775420, INT, 'Prospectus')
kv('esop', 'Vested ESOPs outstanding', 10590880, INT, 'Prospectus')
kv('exp', 'Offer expenses borne by company (Rs cr)', 55.915, NUM, 'Prospectus (total offer expenses Rs 60.9 cr)')
kv('net', 'Net proceeds of fresh issue (Rs cr)', '=B{fresh}-B{exp}'.format(**iv.k), NUM, 'Prospectus: 794.1')
kv('use', 'Of which: into Si Creva as Tier I capital (Rs cr)', 637.5, NUM, 'Prospectus; FY27')
kv('gcp', 'Of which: general corporate purposes (Rs cr)', 156.585, NUM, 'Prospectus; FY27')
iv.gap()
iv.head('At the price', ['Floor', 'Cap / offer'])
k = iv.k


def two(key, label, f, fmt=NUM):
    iv.row(key, label, [f.format(c=c, **iv.k) for c in 'BC'], fmt)


E = 'E'
iv.row('px', 'Price (Rs)', [f"=B{k['floor']}", f"=B{k['cap']}"], INT)
two('newsh', 'New shares (crore)', '=$B${fresh}/{c}{px}', RS)
two('post', 'Post-offer paid-up shares (crore)', '=$B${pre}/1e7+{c}{newsh}', RS)
two('postd', 'Post-offer fully diluted shares (crore)', '={c}{post}+$B${esop}/1e7', RS)
two('mcap', 'Post-offer market value, paid-up (Rs cr)', '={c}{px}*{c}{post}')
two('mcapd', 'Post-offer market value, fully diluted (Rs cr)', '={c}{px}*{c}{postd}')
two('ofsv', 'Offer for sale value (Rs cr)', '=$B${ofs}*{c}{px}/1e7')
two('size', 'Total offer size (Rs cr)', '=$B${fresh}+{c}{ofsv}')
two('dil', 'Offer as % of post-offer paid-up shares', '=({c}{newsh}+$B${ofs}/1e7)/{c}{post}', PCT)
two('bvp', 'Dec-25 equity plus net proceeds (Rs cr)', '=BS!$E$%d+$B${net}' % B['eq'])
two('pe1', 'P/E on FY25 PAT, post-offer diluted (x)', '={c}{mcapd}/PL!$D$%d' % P['pat'], X)
two('pe2', 'P/E on annualised 9M FY26 PAT, post-offer diluted (x)', '={c}{mcapd}/(PL!$E$%d*4/3)' % P['pat'], X)
two('pb0', 'P/BV pre-offer: price / (Dec-25 equity per diluted share) (x)', '={c}{px}/(BS!$E$%d/(($B${pre}+$B${esop})/1e7))' % B['eq'], X)
two('pb', 'P/BV post-offer, paid-up (x)', '={c}{mcap}/{c}{bvp}', X)
two('pbd', 'P/BV post-offer, fully diluted (x; option exercise money ignored)', '={c}{mcapd}/{c}{bvp}', X)
two('nnpa', 'Net Stage 3 loans Dec-25 (Rs cr)', "=%s!$E$%d-%s!$E$%d" % (aq.n, A['s3'], aq.n, A['e3']))
two('pabv', 'P/ABV post-offer, fully diluted (x)', '={c}{mcapd}/({c}{bvp}-{c}{nnpa})', X)
two('paum', 'Market value (diluted) / AUM Dec-25 (x)', "={c}{mcapd}/%s!$E$%d" % (lb.n, L['aum']), X)
iv.note('Note is written as of the offer. Nothing reported after 5-May-2026 is used, other than the listing date.')

# ---------------- Industry and flags
ind.head('Industry (industry report quoted in the Prospectus)', [''])
for t in ['Systemic credit: Rs 138 trn (FY20) to Rs 242 trn (FY25), 12% CAGR; expected Rs 488 trn by FY30 (15% CAGR).',
          'Personal loan book: Rs 6.5 trn (FY20) to Rs 14.7 trn (FY25), about 18% CAGR; projected Rs 36.5-39.6 trn by FY30 (20-22% CAGR).',
          'NBFC personal loans Rs 3.6 trn and loan against property Rs 2.5 trn (FY25), both projected to grow at 30-32% CAGR to FY30.',
          'NBFC loan against property disbursals: Rs 0.3 trn (FY20) to Rs 1.4 trn (FY25); NBFC share up from 14% to 27%.',
          'Co-lending disbursals about Rs 870 bn in FY25.',
          'Digital lending to the mass market projected to reach Rs 4.1 trn by FY30 (48% CAGR).',
          'Household credit to GDP 45.6% (Q3 CY25) against 68.0% in the US and 73.9% in the UK.']:
    ind.row(None, t, [])
ind.gap()
ind.head('Structure', [''])
for t in ['OnEMI Technology Solutions owns the Kissht platform and does marketing and customer acquisition. It does no underwriting.',
          'Lending is done by the wholly owned subsidiary Si Creva Capital Services, an RBI-registered NBFC in the middle layer (15% CRAR minimum).',
          'Off-book: seven lending partners under 100-0, co-lending and direct assignment; the group gives first loss default guarantees on 100-0 and co-lending.',
          'The note therefore analyses the company on a consolidated basis, as a lender plus a fee business.']:
    ind.row(None, t, [])
ind.gap()
ind.head('Points to check or flag in the note', [''])
for t in ['Data stops at 31-Dec-2025 (9M FY26). There is no full FY26 and no 9M FY25 comparative, so 9M growth in flows cannot be computed.',
          '94% of AUM is unsecured personal loans; off-book AUM is 49% of AUM (39% a year earlier).',
          'Credit cost is high: on-book impairment plus guarantee ECL was Rs 472 cr in 9M FY26 and Rs 389 cr in FY25.',
          'Model ECL is topped up by a management overlay of about Rs 135 cr (FY24 to Dec-25). It is part of the allowance on the balance sheet.',
          'Gross NPA rose from 0.05% (FY23) and 0.79% (FY24) to 2.89% (FY25) and 2.90% (Dec-25). Disclosed NNPA 0.38% with 86.9% coverage.',
          'Prospectus inconsistency: write-offs in the 9M FY26 stage movement table are Rs 1,460.5 cr against a P&L charge of Rs 295.3 cr; '
          'that table also shows more ECL than exposure on new Stage 3 credit. FY23-FY25 tie approximately.',
          'FY24 to FY25: disbursement fell 47% as tenure was lengthened (2.9 to 9.7 months); PAT fell 19%.',
          'The offer P/B of 0.91x printed in the peer table leaves out converted preference shares. Post-offer P/BV is about 1.4x to 1.5x at Rs 171.',
          'Cost of borrowing is high for an NBFC (15.4% annualised on the company basis); Si Creva is rated A-.',
          'FIU-IND had classified Si Creva as a High Risk Financial Institution for non-compliance under PMLA (show cause notice); the company says it is resolved.',
          'Enforcement Directorate (Hyderabad) summons to Si Creva in March 2023; no further communication received.',
          'Si Creva has filed 33,272 cheating complaints against defaulting borrowers (Rs 386.5 cr involved). A sign of collection practice and reputation risk.',
          'Promoter Ranvir Singh has income tax demands of Rs 7.4 cr and Rs 17.6 cr under appeal. Director Yogesh Chadha is party to a PNB recovery case (Rs 13.1 cr).',
          'Corporate guarantee of Rs 1,734 cr by the company for Si Creva; guarantee under business correspondent arrangements Rs 43.9 cr.',
          'No dividend history in the periods shown.',
          'Lot size, bid dates, anchor amount and listing date are from press reports; the price band advertisement was not obtained.']:
    ind.row(None, t, [])
for r in ind.ws.iter_rows(min_row=4, max_col=1):
    r[0].alignment = Alignment(wrap_text=True, vertical='top')

# ---------------- Checks
ck.head('Difference (workbook less Prospectus figure)')


def chk(label, ref, rhp, scale=10):
    vals = R(rhp)
    ck.row(None, label, [f"=ROUND({ref.format(c=c)}-{v / scale if scale else v},1)" for c, v in zip(COL, vals)], NUM)


def diff(label, f):
    ck.row(None, label, [f.format(c=c) for c in COL], NUM)


chk('Revenue from operations', 'PL!{c}%d' % P['rev'], '15599.00 13374.65 16744.46 9844.57')
chk('Total income', 'PL!{c}%d' % P['ti'], '15839.28 13526.88 17003.02 10015.05')
chk('Total expenses', 'PL!{c}%d' % P['te'], '13174.86 11364.24 14328.61 9775.52')
chk('Profit before tax', 'PL!{c}%d' % P['pbt'], '2664.42 2162.64 2674.41 239.53')
chk('Profit after tax', 'PL!{c}%d' % P['pat'], '1992.69 1606.21 1972.90 276.67')
diff('Impairment break-up adds to the total', "=ROUND(SUM(PL!{c}%d:{c}%d)-PL!{c}%d,1)" % (P['i1'], P['i3'], P['imp']))
diff('Finance cost break-up adds to the total', "=ROUND(SUM(PL!{c}%d:{c}%d)-PL!{c}%d,1)" % (P['f1'], P['f5'], P['fin']))
diff('Other expense break-up adds to the total', "=ROUND(SUM(PL!{c}%d:{c}%d)-PL!{c}%d,1)" % (P['o0'], P['o19'], P['oth']))
chk('Total assets', 'BS!{c}%d' % B['ta'], '35687.78 27011.04 17965.25 12752.00')
chk('Total equity', 'BS!{c}%d' % B['eq'], '12543.38 10059.94 8045.69 5662.34')
chk('Total liabilities', 'BS!{c}%d' % B['tl'], '23144.40 16951.10 9919.56 7089.66')
diff('Balance sheet balances', "=ROUND(BS!{c}%d-BS!{c}%d,1)" % (B['ta'], B['tle']))
diff('Cash flow closing cash against cash flow statement and balance sheet', "=ROUND('Cash Flow'!{c}%d-BS!{c}%d,1)" % (cf.k['cl'], B['cash']))
chk('AUM', "'Loan Book'!{c}%d" % L['aum'], '59557.53 40866.38 26042.75 12679.28')
diff('On-book plus off-book equals AUM', "=ROUND('Loan Book'!{c}%d+'Loan Book'!{c}%d-'Loan Book'!{c}%d,1)" % (L['onb'], L['off'], L['aum']))
diff('Off-book partners add to off-book AUM', "=ROUND(SUM('Loan Book'!{c}%d:{c}%d)-'Loan Book'!{c}%d,1)" % (L['p1'], L['p7'], L['off']))
diff('Regions add to AUM', "=ROUND(SUM('Loan Book'!{c}%d:{c}%d)-'Loan Book'!{c}%d,1)" % (L['rs'], L['rc'], L['aum']))
diff('Gross loans by stage equal on-book loans', "=ROUND('Asset Quality'!{c}%d-'Loan Book'!{c}%d,1)" % (A['gl'], L['onb']))
diff('Gross loans less allowance equals balance sheet loans', "=ROUND('Asset Quality'!{c}%d-'Asset Quality'!{c}%d-BS!{c}%d-BS!{c}%d,1)" % (A['gl'], A['ecl'], B['lnc'], B['lc']))
diff('Borrowings by instrument equal balance sheet', "=ROUND('Funding & Capital'!{c}%d-BS!{c}%d,1)" % (C['tot'], B['bor']))
ck.row(None, 'CRAR against disclosed % (basis points)', [f"=ROUND(('Funding & Capital'!{c}{C['crar']}-{v})*10000,0)" for c, v in zip(COL, P4('26.69 25.18 25.77 21.13'))], NUM)
ck.row(None, 'Gross NPA against disclosed % (basis points)', [f"=ROUND(('Asset Quality'!{c}{A['g3']}-{v})*10000,0)" for c, v in zip(COL, P4('2.90 2.89 0.79 0.05'))], NUM)
ck.row(None, 'PCR against disclosed % (basis points)', [f"=ROUND(('Asset Quality'!{c}{A['pcr']}-{v})*10000,0)" for c, v in zip(COL, P4('86.88 91.48 100 100'))], NUM)
ck.row(None, 'Cost to income (opex incl. guarantee ECL) against disclosed %, basis points', [f"=ROUND(((PL!{c}{P['emp']}+PL!{c}{P['dep']}+PL!{c}{P['oth']})/(PL!{c}{P['ti']}-PL!{c}{P['fin']})-{v})*10000,0)" for c, v in zip(COL, P4('55.66 54.30 45.54 65.82'))], NUM)
ck.row(None, 'Offer for sale shares by holder less Prospectus total (4,439,788)', ['=Shareholding!D%d-4439788' % sh.k['tot']], INT)
ck.row(None, 'Post-offer paid-up shares less Prospectus total (168,483,022)', ["='Issue & Valuation'!B%d+'Issue & Valuation'!B%d-168483022" % (iv.k['pre'], iv.k['new'])], INT)

for s in wb.worksheets:
    s.freeze_panes = 'B4'
    s.page_setup.orientation = 'landscape'
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 0
    s.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved', OUT)
