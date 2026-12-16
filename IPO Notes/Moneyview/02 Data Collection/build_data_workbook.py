"""Moneyview IPO data collection.
Source: RHP dated 20-Sep-2026 and prospectus dated 28-Sep-2026, restated consolidated. Money is typed in Rs million
as printed and written in Rs crore (/10). Five-period lists are typed in the RHP order (Q1FY27, Q1FY26, FY26, FY25,
FY24) and re-ordered by R() to FY24..Q1FY27."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Moneyview - IPO Data Collection.xlsx')
wb = Workbook()
wb.remove(wb.active)
HDR = PatternFill('solid', fgColor='1F3864')
SEC = PatternFill('solid', fgColor='D9E1F2')
NUM = '#,##0.0;(#,##0.0);-'
INT = '#,##0;(#,##0);-'
PCT = '0.00%;(0.00%);-'
RS = '#,##0.00'
X = '0.00"x"'
PER = ['FY24', 'FY25', 'FY26', 'Q1FY26', 'Q1FY27']
COL = 'BCDEF'
N = None


def R(s):
    """'Q1FY27 Q1FY26 FY26 FY25 FY24' string (RHP order) -> list in FY24..Q1FY27 order."""
    v = []
    for t in s.split():
        neg = t.startswith('(')
        t = t.strip('()').replace(',', '')
        x = 0.0 if t == '-' else float(t)
        v.append(-x if neg else x)
    assert len(v) == 5, s
    return [v[4], v[3], v[2], v[1], v[0]]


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

    def sec(self, label, n=6):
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
        self.row(key, label, R(s) if isinstance(s, str) else s, NUM, True, bold)

    def fx(self, key, label, f, fmt=NUM, bold=False, cols=COL):
        """f is a template using {c} (column) and {key} (row number of key on this sheet)."""
        self.row(key, label, [f.format(c=c, **self.k) for c in cols], fmt, False, bold)

    def note(self, text):
        self.ws.cell(self.r, 1, text).font = F(italic=True, color='595959')
        self.r += 1

    def gap(self):
        self.r += 1


# ---------------- tabs
iv = Sheet('Issue & Valuation', 'Moneyview Limited - offer and valuation')
pl = Sheet('PL', 'Restated consolidated profit and loss')
bs = Sheet('BS', 'Restated consolidated balance sheet')
cf = Sheet('Cash Flow', 'Restated consolidated cash flow')
rt = Sheet('Ratios', 'Ratios', 'Computed from PL, BS and Loan Book. Q1FY27 average-balance ratios are annualised (x4)')
lb = Sheet('Loan Book', 'Disbursals, managed AUM and default loss guarantees')
aq = Sheet('Asset Quality', 'Stages, provisions, write-offs and guarantee losses (on-book = subsidiary WFPL)')
fc = Sheet('Funding & Capital', 'Borrowings, capital adequacy (subsidiary WFPL) and liquidity')
op = Sheet('Operations', 'Operating metrics')
sh = Sheet('Shareholding', 'Shareholding, offer for sale, board', 'Shares in numbers', (56, 18, 18, 18, 18))
pe = Sheet('Peers', 'Listed peers as given in the RHP', 'Prices of 18-Sep-2026', (40, 14, 16, 14, 14, 14, 14, 14, 14))
ind = Sheet('Industry & Flags', 'Industry data and points to check', 'From the industry report quoted in the RHP, and our own notes', (120, 18))
ck = Sheet('Checks', 'Ties to RHP totals (every difference should be zero)')

# ---------------- PL
pl.head('Rs crore')
pl.sec('Income')
pl.m('fee', 'Fees and commission income', '6328.65 3917.61 18994.55 14867.98 10153.77')
pl.m('il', 'Interest income on portfolio loans', '3871.66 2829.16 13127.00 7890.46 3008.33')
pl.m('gain', 'Gain on derecognition (direct assignment)', '97.99 81.25 970.24 285.48 57.46')
pl.m('ooi', 'Other operating income (interest on lien deposits)', '112.83 102.44 419.79 347.54 204.14')
pl.fx('rev', 'Revenue from operations', '=SUM({c}{fee}:{c}{ooi})', bold=True)
pl.m('oi', 'Other income', '239.79 98.70 531.16 393.83 468.71')
pl.fx('ti', 'Total income', '={c}{rev}+{c}{oi}', bold=True)
pl.sec('Expenses')
pl.m('fin', 'Finance costs', '1881.27 1335.19 6316.90 3698.21 1255.38')
pl.m('emp', 'Employee benefits expense', '933.76 611.87 2819.36 2224.56 1570.52')
pl.m('dep', 'Depreciation and amortisation', '31.74 23.11 98.79 89.51 48.60')
pl.m('oth', 'Other expenses', '2862.63 2157.42 9632.34 7903.60 6507.71')
pl.m('imp', 'Impairment of financial instruments', '2614.03 2004.30 9835.28 6677.30 2527.17')
pl.fx('te', 'Total expenses', '={c}{fin}+{c}{emp}+{c}{dep}+{c}{oth}+{c}{imp}', bold=True)
pl.fx('pbe', 'Profit before exceptional items and tax', '={c}{ti}-{c}{te}', bold=True)
pl.m('exc', 'Exceptional items, (gain)/loss', '(2.32) - 2066.53 - -')
pl.fx('pbt', 'Profit before tax', '={c}{pbe}-{c}{exc}', bold=True)
pl.m('ctx', 'Current tax (incl. on exceptional items)', '730.40 300.26 903.35 866.79 461.54')
pl.m('dtx', 'Deferred tax', '(138.55) (74.51) (56.86) (77.43) (189.98)')
pl.fx('pat', 'Profit after tax', '={c}{pbt}-{c}{ctx}-{c}{dtx}', bold=True)
pl.m('excn', 'Exceptional items net of tax, (gain)/loss', '(1.74) - 1546.39 - -')
pl.fx('patx', 'PAT before exceptional items', '={c}{pat}+{c}{excn}', bold=True)
pl.m('oci', 'Other comprehensive income', '(0.31) (2.94) 14.30 9.53 4.76')
pl.row('eps', 'Basic EPS (Rs)', R('1.13 0.44 1.60 1.60 1.20'), RS)
pl.row('epsd', 'Diluted EPS (Rs)', R('1.12 0.43 1.57 1.58 1.19'), RS)
pl.gap()
pl.sec('Exceptional items - break-up (note 38, pre-tax)')
pl.m('x1', 'Cyber fraud loss at WFPL (net of recoveries)', '(2.32) - 466.53 - -')
pl.m('x2', 'One-time incentive to MD & CEO', '- - 1600.00 - -')
pl.sec('Impairment - break-up (note 36)')
pl.m('i1', 'Loans written off, net of recoveries', '1456.85 679.64 4298.34 2600.70 744.17')
pl.m('i2', 'Change in ECL allowance on loans (balance)', '144.15 500.50 1026.60 859.68 471.04')
pl.m('i3', 'Default loss guarantee (DLG) expense', '1013.03 824.16 4510.34 3216.92 1311.96')
pl.sec('Other expenses - break-up (note 37)')
oe = [('Marketing and direct sourcing cost', '1220.90 1073.45 4391.09 4265.64 4242.84'),
      ('Outsource service cost (mainly collection)', '822.66 617.69 2907.04 1965.85 1136.28'),
      ('Information technology maintenance', '381.89 158.20 893.07 646.57 429.38'),
      ('Transaction processing cost', '124.83 88.04 376.76 517.00 295.64'),
      ('Legal and professional', '123.20 111.50 505.40 280.44 169.03'),
      ('Rates and taxes', '101.07 54.92 311.54 99.45 175.73'),
      ('Miscellaneous', '51.08 26.34 128.41 61.88 39.54'),
      ('Rent', '18.78 13.86 57.54 34.33 9.84'),
      ('CSR', '15.24 12.17 48.69 27.85 9.43'),
      ('Payment to directors', '2.98 1.25 12.80 4.59 -')]
for i, (lab, s) in enumerate(oe):
    pl.m('o%d' % i, lab, s)
pl.gap()
pl.m('esop', 'Of staff cost: share based payments', '160.15 54.86 591.24 274.61 239.88')

# ---------------- BS
bs.head('Rs crore (as at period end)')
bs.sec('Assets')
for k, lab, s in [
        ('cash', 'Cash and cash equivalents', '13423.04 6523.16 10270.94 5610.51 4574.11'),
        ('bank', 'Other bank balances', '53.90 15.13 155.04 124.52 220.67'),
        ('invc', 'Investments - current', '524.70 612.03 490.96 571.40 971.39'),
        ('invn', 'Investments - non-current (G-secs)', '1743.96 - 1449.65 - -'),
        ('rec', 'Trade receivables', '5084.12 4239.32 4566.10 3644.61 3581.73'),
        ('lnc', 'Loans (net) - non-current', '11487.27 12452.59 12610.70 11474.70 7247.72'),
        ('lc', 'Loans (net) - current', '42304.73 30922.07 40465.85 26229.10 12360.35'),
        ('ofa1', 'Other financial assets - non-current (mostly lien deposits)', '1433.22 929.08 1316.50 1239.14 439.60'),
        ('ofa2', 'Other financial assets - current (mostly lien deposits)', '8093.43 6339.59 7496.12 5613.38 4416.22'),
        ('ita', 'Income tax assets (net)', '451.30 596.07 667.81 511.66 741.05'),
        ('dta', 'Deferred tax assets (net)', '584.74 469.93 446.08 394.42 320.31'),
        ('ppe', 'Property, plant and equipment', '126.52 82.10 102.87 89.90 32.76'),
        ('rou', 'Right-of-use assets', '289.03 212.37 232.36 219.81 175.75'),
        ('gw', 'Goodwill', '331.77 331.77 331.77 331.77 -'),
        ('ia', 'Other intangible assets', '59.74 79.17 64.36 84.59 5.25'),
        ('onca', 'Other non-current assets', '1.53 1.24 2.51 4.12 1.57'),
        ('oca', 'Other current assets', '425.90 242.60 378.92 180.57 106.53')]:
    bs.m(k, lab, s)
bs.fx('ta', 'Total assets', '=SUM({c}{cash}:{c}{oca})', bold=True)
bs.sec('Equity and liabilities')
bs.m('sc', 'Equity share capital', '382.16 382.16 382.16 382.16 352.87')
bs.m('ie', 'Instruments entirely equity in nature (CCPS)', '21.45 23.46 21.45 23.46 21.43')
bs.m('ore', 'Other equity', '23748.42 19504.45 21850.62 18781.02 15692.14')
bs.fx('eq', 'Total equity', '={c}{sc}+{c}{ie}+{c}{ore}', bold=True)
bs.m('bnc', 'Borrowings - non-current', '21309.71 15186.27 20196.41 12011.24 4223.75')
bs.m('bc', 'Borrowings - current', '33537.87 25515.12 31373.97 22122.43 12865.43')
bs.fx('bor', 'Total borrowings', '={c}{bnc}+{c}{bc}', bold=True)
for k, lab, s in [
        ('ll', 'Lease liabilities - non-current', '265.92 215.54 233.00 219.13 169.62'),
        ('llc', 'Lease liabilities - current', '52.22 14.13 25.76 13.35 8.74'),
        ('tp', 'Trade payables', '2149.95 1223.96 1691.10 1164.60 910.95'),
        ('ofl', 'Other financial liabilities (incl. DLG provision)', '4011.18 1461.86 4687.81 1047.38 492.71'),
        ('ocl', 'Other current liabilities', '602.50 328.23 381.83 409.83 362.34'),
        ('pnc', 'Provisions - non-current', '170.34 98.97 136.27 81.19 59.09'),
        ('pc', 'Provisions - current', '79.10 53.79 68.16 42.21 35.94'),
        ('itl', 'Current tax liabilities', '88.08 40.28 - 26.20 -')]:
    bs.m(k, lab, s)
bs.fx('tl', 'Total liabilities', '={c}{bor}+SUM({c}{ll}:{c}{itl})', bold=True)
bs.fx('tle', 'Total equity and liabilities', '={c}{eq}+{c}{tl}', bold=True)
bs.gap()
bs.m('dlgp', 'Of other financial liabilities: DLG provision', '1450.95 676.85 1347.01 487.44 283.78')

# ---------------- Cash flow
cf.head('Rs crore')
cf.m('pbt', 'Profit before tax', '2329.81 897.27 3273.54 3192.11 1983.03')
cf.m('opb', 'Operating profit before working capital changes', '4230.09 1881.00 9358.60 7054.65 2751.99')
cf.m('dloan', 'Increase in loans', '(2317.02) (6716.92) (20304.04) (21116.03) (17035.82)')
cf.m('cfu', 'Cash from/(used in) operations', '1596.84 (5055.64) (8455.30) (13750.10) (15397.76)')
cf.m('tax', 'Income taxes paid (net)', '(425.69) (370.80) (1053.72) (456.95) (929.60)')
cf.fx('cfo', 'Cash flow from operating activities', '={c}{cfu}+{c}{tax}', bold=True)
cf.m('cfi', 'Cash flow from investing activities', '(916.43) (169.56) (2308.49) (1352.95) 4522.14', bold=True)
cf.m('iss', 'Equity and CCPS issued, less issue expenses and option buyback', '- - 35.00 433.13 950.40')
cf.m('bin', 'Proceeds from borrowings', '13317.53 15632.39 54424.99 40455.94 20720.84')
cf.m('bout', 'Repayment of borrowings', '(10323.70) (9047.20) (37598.66) (24126.16) (6471.29)')
cf.m('lse', 'Lease payments and interest paid on borrowings', '(96.45) (76.54) (383.39) (166.51) (21.88)')
cf.fx('cff', 'Cash flow from financing activities', '=SUM({c}{iss}:{c}{lse})', bold=True)
cf.fx('net', 'Net change in cash', '={c}{cfo}+{c}{cfi}+{c}{cff}', bold=True)
cf.m('op_', 'Opening cash', '10270.94 5610.51 5610.51 4574.11 1201.26')
cf.fx('cl', 'Closing cash', '={c}{op_}+{c}{net}', bold=True)

# ---------------- Loan book
lb.head('Rs crore')
lb.sec('Personal loans through the platform')
lb.m('dis', 'Loan disbursals', '71519.55 50992.90 230985.19 176211.18 145271.56')
lb.m('aum', 'Managed AUM', '225201.65 177078.39 213801.37 167151.41 128848.26')
lb.m('onb', 'On-book (gross loans of WFPL)', '56574.59 45496.63 55713.01 39329.76 20374.36')
lb.fx('off', 'Off-book (partner lenders)', '={c}{aum}-{c}{onb}')
lb.fx('onbs', 'On-book share of managed AUM', '={c}{onb}/{c}{aum}', PCT)
lb.row('rep', 'Repeat-borrower share of managed AUM', [0.4208, 0.5290, 0.6086, N, 0.6270], PCT)
lb.sec('Default loss guarantee (DLG)')
lb.m('dlgd', 'DLG disbursals', [N, 112825.20, 132718.00, 26278.35, 48346.94])
lb.row('dlgp', 'DLG outstanding as % of net worth (RHP)', R('0.4392 0.3801 0.4136 0.3689 0.2840'), PCT)
lb.note('Long-tenure loans are 71.72% of managed AUM at Jun-26 (average about Rs 96,000, 23 months); the small-ticket product averages Rs 20,000 and 8 months.')

# ---------------- Asset quality
aq.head('Rs crore')
aq.sec('On-book loans by stage (note 45)')
aq.m('s1', 'Gross Stage 1', '53185.41 43008.96 52675.04 37425.87 19660.21')
aq.m('s2', 'Gross Stage 2', '1849.91 1311.68 1513.68 1164.19 523.28')
aq.m('s3', 'Gross Stage 3', '1539.27 1175.99 1524.29 739.70 190.87')
aq.fx('gl', 'Gross loans', '={c}{s1}+{c}{s2}+{c}{s3}', bold=True)
aq.m('e1', 'Allowance - Stage 1', '1116.66 955.33 1071.54 840.58 420.81')
aq.m('e2', 'Allowance - Stage 2', '450.94 278.76 396.54 226.90 191.85')
aq.m('e3', 'Allowance - Stage 3', '1214.99 887.88 1168.38 558.48 153.63')
aq.fx('ecl', 'Total allowance', '={c}{e1}+{c}{e2}+{c}{e3}', bold=True)
aq.fx('g3', 'Gross Stage 3 ratio', '={c}{s3}/{c}{gl}', PCT, True)
aq.fx('n3', 'Net Stage 3 ratio', '=({c}{s3}-{c}{e3})/({c}{gl}-{c}{e3})', PCT, True)
aq.fx('pcr', 'Stage 3 coverage', '={c}{e3}/{c}{s3}', PCT)
aq.fx('g2', 'Gross Stage 2 ratio', '={c}{s2}/{c}{gl}', PCT)
aq.fx('ecls', 'Total allowance to gross loans', '={c}{ecl}/{c}{gl}', PCT)
aq.sec('Losses')
aq.row('wo', 'Loans written off, net (on-book)', ["=PL!%s%d" % (c, pl.k['i1']) for c in COL])
aq.row('dl', 'DLG expense (off-book)', ["=PL!%s%d" % (c, pl.k['i3']) for c in COL])
aq.sec('Platform-wide indicators (all managed AUM)')
aq.row('al', 'Annualised losses (90+ DPD flow plus write-offs) on average managed AUM', R('0.0690 0.0697 0.0695 0.0707 0.0793'), PCT)
aq.row('bo', 'Bounce rate, current bucket (month at period end)', R('0.0636 0.0753 0.0637 0.0743 0.0792'), PCT)
aq.row('rr', 'Collection roll rate (month at period end)', R('0.0139 0.0192 0.0141 0.0184 0.0223'), PCT)

# ---------------- Funding and capital
fc.head('Rs crore')
fc.sec('Borrowings by instrument')
fc.m('ncd', 'Non-convertible debentures', '34291.18 23972.58 33721.96 18898.24 6469.45')
fc.m('cp', 'Commercial paper', '2000.00 250.00 570.00 350.00 250.00')
fc.m('tlb', 'Term loans from banks', '8469.34 5428.58 8435.62 4041.11 3256.90')
fc.m('tlf', 'Term loans from financial institutions', '4273.77 3814.88 3429.59 4411.01 7020.55')
fc.m('ptc', 'Securitisation liabilities', '6849.34 8006.24 6578.92 6886.78 257.37')
fc.m('eir', 'Effective interest rate adjustment', '(1036.05) (770.89) (1165.71) (453.47) (165.09)')
fc.fx('tot', 'Total borrowings', '=SUM({c}{ncd}:{c}{eir})', bold=True)
fc.row('coc', 'Average cost of borrowings (quarters annualised)', R('0.1414 0.1427 0.1474 0.1444 0.1271'), PCT)
fc.sec('Capital adequacy of Whizdm Finance (WFPL); minimum 15%, Tier I 10%')
fc.m('t1', 'Tier I capital', '13588.71 10233.23 13500.82 9303.30 6059.72')
fc.m('t2', 'Tier II capital', '- - - - 271.29')
fc.m('rwa', 'Risk weighted assets', '55871.19 43692.07 56261.26 38257.38 23750.19')
fc.fx('crar', 'CRAR', '=({c}{t1}+{c}{t2})/{c}{rwa}', PCT, True)
fc.fx('tier1', 'Tier I', '={c}{t1}/{c}{rwa}', PCT)
fc.row('lcr', 'Liquidity coverage ratio of WFPL (minimum 100%)', [N, N, 1.6643, N, 1.7427], PCT)
fc.sec('WFPL standalone (RHP)')
fc.m('weq', 'Total equity', '15713.10 11814.93 15277.68 10536.08 6221.84')
fc.m('wbor', 'Total borrowings', '52607.43 38576.07 48851.88 32042.97 17089.17')
fc.m('wrev', 'Revenue from operations', '4463.88 3128.52 15174.94 8798.77 3547.88')
fc.m('wpat', 'Profit after tax', '434.33 284.16 1500.87 813.59 173.77')
fc.gap()
fc.head('Borrowings at 30-Jun-2026', ['Sanctioned', 'Outstanding'])
for k, lab, a, b in [('y1', 'Term loans from banks and institutions (incl. securitisation)', 26754.34, 19341.11),
                     ('y2', 'Working capital facilities', 650.00, 0), ('y3', 'Non-convertible debentures', 44690.00, 33539.49),
                     ('y4', 'Commercial paper', 2000.00, 1966.98)]:
    fc.row(k, lab, [a / 10, b / 10])
fc.row('yt', 'Total', ['=SUM(B%d:B%d)' % (fc.k['y1'], fc.k['y4']), '=SUM(C%d:C%d)' % (fc.k['y1'], fc.k['y4'])], bold=True)
fc.note('Rates: term loans 7.50-14.90%, NCD coupons 11.15-15.00%, commercial paper 11.00-12.50%. The company guarantees WFPL borrowings (Rs 4,464 cr at Jun-26).')
fc.note('WFPL ratings (India Ratings): A-/Stable and A1 at Jun-26, up from BBB+ (Positive)/A2; outlook revised to Positive on 11-Aug-2026.')
fc.note('Contractual borrowing outflow incl. interest at Jun-26: up to 1 year Rs 3,844 cr; 1-3 years Rs 2,230 cr; 3-5 years Rs 99 cr. 50 debt partners, 17 of them banks.')

# ---------------- Ratios
rt.head('Ratio')
P, B, L, A = pl.k, bs.k, lb.k, aq.k
Q = lb.n
rt.sec('Growth (year on year; Q1FY27 on Q1FY26)')
for label, sheet, row in [('Managed AUM', Q, L['aum']), ('On-book loans', Q, L['onb']), ('Disbursals', Q, L['dis']),
                          ('Total income', 'PL', P['ti']), ('PAT (reported)', 'PL', P['pat']), ('PAT before exceptional items', 'PL', P['patx'])]:
    rt.row(None, label, [N, f"={sheet}!C{row}/{sheet}!B{row}-1", f"={sheet}!D{row}/{sheet}!C{row}-1", N,
                         f"={sheet}!F{row}/{sheet}!E{row}-1"], PCT)


def avg(label, num, sheet, row):
    """Average-balance ratio for FY25, FY26 and Q1FY27 (annualised; opening balance Mar-26)."""
    vals = [N] * 5
    for c, o, mult in [('C', 'B', ''), ('D', 'C', ''), ('F', 'D', '*4')]:
        vals['BCDEF'.index(c)] = f"=({num.format(c=c)}){mult}/(({sheet}!{o}{row}+{sheet}!{c}{row})/2)"
    rt.row(None, label, vals, PCT)


rt.sec('On average managed AUM')
for label, expr in [('Fees and commission income', 'PL!{c}%d' % P['fee']), ('Total income less finance cost', f"PL!{{c}}{P['ti']}-PL!{{c}}{P['fin']}"),
                    ('Operating expenses (staff + other)', f"PL!{{c}}{P['emp']}+PL!{{c}}{P['oth']}"),
                    ('Impairment (on-book credit cost + DLG)', 'PL!{c}%d' % P['imp']),
                    ('Profit before exceptional items and tax', 'PL!{c}%d' % P['pbe'])]:
    avg(label, expr, Q, L['aum'])
rt.sec('On-book lending')
avg('Yield on average gross loans (portfolio interest)', 'PL!{c}%d' % P['il'], Q, L['onb'])
avg('Cost of borrowings (finance cost / average borrowings)', 'PL!{c}%d' % P['fin'], 'BS', B['bor'])
avg('Credit cost on average gross loans (write-offs + ECL change)', f"PL!{{c}}{P['i1']}+PL!{{c}}{P['i2']}", Q, L['onb'])
avg('WFPL return on average equity', "'Funding & Capital'!{c}%d" % fc.k['wpat'], "'Funding & Capital'", fc.k['weq'])
rt.sec('Off-book guarantees')
rt.row(None, 'DLG expense / DLG disbursals', [N] + [f"=PL!{x}{P['i3']}/{Q}!{x}{L['dlgd']}" for x in 'CDEF'], PCT)
rt.sec('Consolidated returns')
avg('RoA on average total assets (reported)', 'PL!{c}%d' % P['pat'], 'BS', B['ta'])
avg('RoE (reported)', 'PL!{c}%d' % P['pat'], 'BS', B['eq'])
avg('RoE before exceptional items', 'PL!{c}%d' % P['patx'], 'BS', B['eq'])
rt.sec('Efficiency, leverage, per share')
rt.row('ci', 'Cost / net total income (staff + other + depreciation)', [f"=(PL!{c}{P['emp']}+PL!{c}{P['oth']}+PL!{c}{P['dep']})/(PL!{c}{P['ti']}-PL!{c}{P['fin']})" for c in COL], PCT)
rt.row('lev', 'Borrowings / equity', [f"=BS!{c}{B['bor']}/BS!{c}{B['eq']}" for c in COL], X)
rt.row('ae', 'Total assets / equity', [f"=BS!{c}{B['ta']}/BS!{c}{B['eq']}" for c in COL], X)
rt.row('etr', 'Effective tax rate', [f"=(PL!{c}{P['ctx']}+PL!{c}{P['dtx']})/PL!{c}{P['pbt']}" for c in COL], PCT)
rt.row('nav', 'Net asset value per share as given in the RHP (Rs)', [N, N, 14.57, N, 15.73], RS)

# ---------------- Operations
op.head('Metric')
op.row('reg', 'Registered users (million)', R('140.28 114.38 134.14 109.59 83.27'), NUM)
op.row('mon', 'Monetised users (million)', R('11.90 8.14 10.75 7.45 4.62'), NUM)
op.fx('monp', 'Monetised / registered', '={c}{mon}/{c}{reg}', PCT)
op.row('nlr', 'Net loan revenue (Rs crore)', [v / 10 for v in R('6405.69 4375.09 19760.62 14473.11 10864.69')], NUM)
op.row('lm', 'Loan margin (net loan revenue / disbursals)', R('0.0896 0.0858 0.0855 0.0821 0.0748'), PCT)
op.row('opx', 'Operating expenses, RHP basis (Rs crore)', [v / 10 for v in R('3636.24 2714.43 11860.46 9853.55 7838.35')], NUM)
op.row('emp', 'Employees', [471, 667, 725, 669, 798], INT)
op.row('pl_', 'Personal loan partner lenders', [18, 18, 22, 18, 22], INT)
op.row('mk', 'Marketing cost / disbursals', [0.0292, 0.0242, 0.0190, 0.0211, 0.0171], PCT)
op.note('Jun-26: 48 financial partners, over 50% of staff in technology and data roles, coverage of 99% of PIN codes, no branches.')

# ---------------- Shareholding
sh.head('Holder (pre-offer, fully diluted, date of RHP)', ['Shares', '% holding', 'OFS shares', 'Promoter?'])
hold = [('Accel India IV (Mauritius) Limited', 226379856, 16377500, N), ('Internet Fund III Pte. Ltd.', 212260098, 15356000, N),
        ('Sanjay Aggarwal (ED & CTO)', 159002825, 13548300, 'Promoter'), ('Ribbit Capital', 156982839, 11356900, N),
        ('Puneet Agarwal (MD & CEO)', 133275275, 13548300, 'Promoter'), ('Accel Growth IV Holdings (Mauritius)', 110745048, 8011900, N),
        ('Apis Growth II (Mimosa) Pte. Ltd.', 101811060, N, N), ('NLI Strategic Venture Investment', 58962690, 4265600, N),
        ('TI JPNIN India Holdco', 51768330, 3745200, N), ('Agarwal Family Trust', 47000000, N, 'Promoter group'),
        ('Crimson Winter Limited', 46729461, 10000000, N), ('Evolvence India Fund IV', 35683221, N, N),
        ('DI Investment LLC', 25976850, 2349100, N), ('TI Platform SMRS SMA', 21897708, N, N), ('Lok Capital IV LLC', 20627877, N, N)]
hold.append(('All others (incl. rest of promoter group, ESOP trust)', 1539643033 - sum(h[1] for h in hold), 1935400, N))
first = sh.r
last = first + len(hold) - 1
for name, n, o, p_ in hold:
    sh.row(None, name, [n, f'=B{sh.r}/B${last + 1}', o, p_], INT)
    sh.ws.cell(sh.r - 1, 3).number_format = PCT
sh.row('tot', 'Total', [f'=SUM(B{first}:B{last})', f'=SUM(C{first}:C{last})', f'=SUM(D{first}:D{last})'], INT, bold=True)
sh.ws.cell(sh.r - 1, 3).number_format = PCT
sh.note('The "All others" OFS figure is Chitra Agarwal (19,35,400 shares). Promoters and promoter group together: 36,88,75,776 shares (23.96%).')
sh.note('Promoters alone hold 19.55% before the offer, below the 20% minimum contribution; the RHP uses the alternate route under the SEBI ICDR rules.')
sh.gap()
sh.head('Board and senior management', ['Role'])
for n, role in [('Puneet Agarwal', 'Managing Director and CEO (promoter)'), ('Sanjay Aggarwal', 'Executive Director and CTO (promoter)'),
                ('Subrata Mitra', 'Non-Executive Director (nominee of Accel)'), ('Sameer Kumar Baisiwala', 'Independent Director'),
                ('Alpana Parida', 'Independent Director'), ('Anil Berera', 'Independent Director'),
                ('Sushma Abburi', 'Chief Product Officer (promoter)'), ('Saurav Goyal', 'Chief Financial Officer'),
                ('Rahul Patidar', 'Chief Risk Officer, WFPL'), ('S V Prasanth Naidu', 'Chief Marketing Officer'),
                ('Ankit Kumar Jain', 'Company Secretary and Compliance Officer')]:
    sh.row(None, n, [role])
    sh.ws.merge_cells(start_row=sh.r - 1, start_column=2, end_row=sh.r - 1, end_column=5)

# ---------------- Peers
pe.head('Company', ['Price (Rs)', 'Revenue FY26 (Rs cr)', 'Diluted EPS FY26', 'NAV/share FY26', 'P/E (x)', 'P/B (x)', 'RoNW FY26'])
for name, px, rev, eps, nav, roe in [('OnEMI Technology Solutions', 355.60, 2179.2, 21.39, 113.05, .2096), ('PB Fintech', 1740.00, 6794.0, 14.46, 158.03, .0917),
                                     ('One97 Communications', 1825.00, 8437.0, 8.55, 250.39, .0461), ('Bajaj Finance', 1027.00, 81982.4, 30.51, 183.21, .1719),
                                     ('SBI Cards', 637.00, 19899.6, 22.77, 166.00, .1372), ('Moneyview (at Rs 34)', 34, 3351.2, 1.57, 14.57, .1785)]:
    r = pe.r
    pe.row(None, name, [px, rev, eps, nav, f'=B{r}/D{r}', f'=B{r}/E{r}', roe])
    for col, fmt in zip(range(2, 9), [RS, NUM, RS, RS, X, X, PCT]):
        pe.ws.cell(r, col).number_format = fmt
pe.note('P/B is computed by us from price and NAV; Moneyview is on pre-offer FY26 NAV. RHP peer average P/E 82.41x. Moneyview RoNW is before exceptional items.')
pe.gap()
pe.head('Operating comparison (RHP)', ['AUM Mar-26 (Rs cr)', 'Disbursals FY26 (Rs cr)', 'PAT FY26 (Rs cr)', 'Net worth Mar-26 (Rs cr)'])
for name, v in [('Moneyview', [21380.1, 23098.5, 242.7, 2225.4]), ('OnEMI', [7066.4, 12810.2, 281.5, 1342.8]), ('PB Fintech', [N, N, 670.1, 7311.8]),
                ('One97', [N, N, 552.0, 16026.0]), ('Bajaj Finance', [509975.0, N, 19332.4, 113999.0]), ('SBI Cards', [56926.0, N, 2166.7, 15797.0])]:
    pe.row(None, name, v)

# ---------------- Issue and valuation
iv.head('Offer terms', ['Value', 'Source'])
for key, label, val, fmt, src in [
        ('fv', 'Face value (Rs)', 1, INT, 'Prospectus'), ('floor', 'Price band - floor (Rs)', 32, INT, 'Price band ad'),
        ('cap', 'Price band - cap / offer price (Rs)', 34, INT, 'Price band ad; prospectus'), ('lot', 'Lot size (shares)', 441, INT, 'Price band ad'),
        ('dates', 'Bid dates', '24-28 September 2026 (anchor 23-Sep)', None, 'Prospectus'),
        ('list', 'Listing', '1-Oct-2026 at Rs 55', None, 'Web listings; not checked with the exchanges'),
        ('fresh', 'Fresh issue (Rs cr)', 750, NUM, 'Prospectus'), ('ofs', 'Offer for sale (shares)', f"={sh.n}!D{sh.k['tot']}", INT, 'Prospectus'),
        ('pre', 'Pre-offer shares, fully diluted', f"={sh.n}!B{sh.k['tot']}", INT, 'RHP'),
        ('exp', 'Total offer expenses (Rs cr)', 90.964, NUM, 'Prospectus; shared pro rata with sellers'),
        ('dlg', 'Use of fresh issue: DLG support (Rs cr)', 325, NUM, 'Rs 125 cr FY27, Rs 200 cr FY28'),
        ('wf', 'Use of fresh issue: capital into WFPL (Rs cr)', 250, NUM, 'FY27'), ('brlm', 'Exchanges', 'NSE (designated) and BSE', None, 'Prospectus')]:
    iv.row(key, label, [val, src], fmt or 'General')
    iv.ws.cell(iv.r - 1, 3).number_format = 'General'
iv.gap()
iv.head('At the price', ['Floor', 'Cap'])
k = iv.k


def two(key, label, f, fmt=NUM):
    iv.row(key, label, [f.format(c=c, **k) for c in 'BC'], fmt)


iv.row('px', 'Price (Rs)', [f"=B{k['floor']}", f"=B{k['cap']}"], INT)
two('newsh', 'New shares (crore)', '=$B${fresh}/{c}{px}', RS)
two('post', 'Post-offer shares, fully diluted (crore)', '=$B${pre}/1e7+{c}{newsh}', RS)
two('mcap', 'Post-offer market value (Rs cr)', '={c}{px}*{c}{post}')
two('ofsv', 'Offer for sale value (Rs cr)', '=$B${ofs}*{c}{px}/1e7')
two('size', 'Total offer size (Rs cr)', '=$B${fresh}+{c}{ofsv}')
two('dil', 'Offer as % of post-offer shares', '=({c}{newsh}+$B${ofs}/1e7)/{c}{post}', PCT)
two('net', 'Net fresh proceeds after company share of expenses (Rs cr)', '=$B${fresh}-$B${exp}*$B${fresh}/{c}{size}')
two('pe1', 'P/E on FY26 reported PAT, post-offer (x)', '={c}{mcap}/PL!$D$%d' % P['pat'], X)
two('pe2', 'P/E on FY26 PAT before exceptional items (x)', '={c}{mcap}/PL!$D$%d' % P['patx'], X)
two('pe3', 'P/E on FY26 diluted EPS, as the price band ad (x)', '={c}{px}/PL!$D$%d' % P['epsd'], X)
two('pe4', 'P/E on annualised Q1FY27 PAT (x)', '={c}{mcap}/(4*PL!$F$%d)' % P['pat'], X)
two('pb0', 'P/BV on Jun-26 NAV per share, pre-offer (x)', '={c}{px}/Ratios!$F$%d' % rt.k['nav'], X)
two('bvp', 'Jun-26 equity plus net fresh proceeds (Rs cr)', '=BS!$F$%d+{c}{net}' % B['eq'])
two('pb', 'P/BV post-offer (x)', '={c}{mcap}/{c}{bvp}', X)
two('nnpa', 'Net Stage 3 loans Jun-26 (Rs cr)', "=%s!$F$%d-%s!$F$%d" % (aq.n, A['s3'], aq.n, A['e3']))
two('pabv', 'P/ABV post-offer (x)', '={c}{mcap}/({c}{bvp}-{c}{nnpa})', X)
two('paum', 'Market value / managed AUM Jun-26 (x)', "={c}{mcap}/%s!$F$%d" % (lb.n, L['aum']), X)

# ---------------- Industry and flags
ind.head('Industry (RHP, "Industry Overview")', [])
for t in ['Retail loan sanctions: about Rs 76.6 trn in FY26, projected Rs 138-151 trn by FY31 (13-15% CAGR).',
          'Unsecured loans: Rs 31.7 trn sanctioned in FY26 (about 44% CAGR FY21-26); projected 17-19% CAGR to FY31.',
          'Personal loans: Rs 2.5 trn (FY21) to Rs 14.8 trn (FY26); projected Rs 33-36 trn by FY31 (18-20% CAGR).',
          'Digital lenders: about 15% of unsecured personal loans sanctioned in FY26; projected 26-27% CAGR to FY31, against 16-18% for non-digital.',
          'The separate industry report on the company site is dated 1-Mar-2026 and uses FY25 figures; the RHP figures above are used.']:
    ind.row(None, t, [])
ind.gap()
ind.head('NBFC status', [])
for t in ['Moneyview Limited is a lending service provider: it originates and services loans for partner lenders for a fee.',
          'On-book lending is in the wholly owned subsidiary Whizdm Finance Pvt Ltd (WFPL), an RBI-registered middle layer NBFC.']:
    ind.row(None, t, [])
ind.gap()
ind.head('Points to check or flag in the note', [])
for t in ['Gross Stage 3 on own book rose from 0.94% (Mar-24) to 2.74% (Mar-26), 2.72% at Jun-26; all on-book loans are unsecured.',
          'Platform-wide annualised losses fell from 7.93% (FY24) to 6.95% (FY26): show the two trends together.',
          'DLG exposure has grown from 28% to 44% of net worth (Jun-26); DLG expense Rs 451 cr in FY26.',
          'P&L impairment mixes own-book credit cost and DLG expense: never divide the total by on-book loans.',
          'Exceptional items in FY26: cyber fraud loss Rs 46.7 cr at WFPL (Aug-2025) and a Rs 160 cr one-time incentive to the MD & CEO.',
          'Cost of borrowings about 14% is high; WFPL is rated A-.',
          'Operating cash flow negative in FY24-FY26 (loan growth); positive Rs 117 cr in Q1FY27.',
          'WFPL had a settlement application with SEBI pending at the RHP date (filed 19-Feb-2026).',
          'Before the note: check the auditor remarks, litigation and related-party sections of the RHP (not collected here).',
          'The issue is over: the listing price is from web listings only.']:
    ind.row(None, t, [])
for r in ind.ws.iter_rows(min_row=4, max_col=1):
    r[0].alignment = Alignment(wrap_text=True, vertical='top')

# ---------------- Checks
ck.head('Difference (model less RHP figure)')


def chk(label, ref, rhp):
    ck.row(None, label, [f"=ROUND({ref.format(c=c)}-{v / 10},1)" for c, v in zip(COL, R(rhp))], NUM)


def same(label, f):
    ck.row(None, label, [f.format(c=c) for c in COL])


chk('Total income', 'PL!{c}%d' % P['ti'], '10650.92 7029.16 34042.74 23785.29 13892.41')
chk('Total expenses', 'PL!{c}%d' % P['te'], '8323.43 6131.89 28702.67 20593.18 11909.38')
chk('Profit before tax', 'PL!{c}%d' % P['pbt'], '2329.81 897.27 3273.54 3192.11 1983.03')
chk('Profit after tax', 'PL!{c}%d' % P['pat'], '1737.96 671.52 2427.05 2402.75 1711.47')
chk('PAT before exceptional items', 'PL!{c}%d' % P['patx'], '1736.22 671.52 3973.44 2402.75 1711.47')
same('Impairment break-up adds to the total', f"=ROUND(PL!{{c}}{P['i1']}+PL!{{c}}{P['i2']}+PL!{{c}}{P['i3']}-PL!{{c}}{P['imp']},1)")
same('Other expense break-up adds to the total', f"=ROUND(SUM(PL!{{c}}{P['o0']}:{{c}}{P['o9']})-PL!{{c}}{P['oth']},1)")
same('Exceptional break-up adds to the total', f"=ROUND(PL!{{c}}{P['x1']}+PL!{{c}}{P['x2']}-PL!{{c}}{P['exc']},1)")
chk('Total assets', 'BS!{c}%d' % B['ta'], '86418.90 64048.22 81048.54 56324.20 35195.01')
chk('Total equity', 'BS!{c}%d' % B['eq'], '24152.03 19910.07 22254.23 19186.64 16066.44')
chk('Total liabilities', 'BS!{c}%d' % B['tl'], '62266.87 44138.15 58794.31 37137.56 19128.57')
same('Balance sheet balances', f"=ROUND(BS!{{c}}{B['ta']}-BS!{{c}}{B['tle']},1)")
chk('Cash from operations', "'Cash Flow'!{c}%d" % cf.k['cfo'], '1171.15 (5426.44) (9509.02) (14207.05) (16327.36)')
chk('Cash from financing', "'Cash Flow'!{c}%d" % cf.k['cff'], '2897.38 6508.65 16477.94 16596.40 15178.07')
chk('Closing cash', "'Cash Flow'!{c}%d" % cf.k['cl'], '13423.04 6523.16 10270.94 5610.51 4574.11')
same('Closing cash equals balance sheet cash', f"=ROUND('Cash Flow'!{{c}}{cf.k['cl']}-BS!{{c}}{B['cash']},1)")
same('Gross loans by stage equal on-book loans', f"=ROUND('Asset Quality'!{{c}}{A['gl']}-'Loan Book'!{{c}}{L['onb']},1)")
same('Gross loans less allowance equals balance sheet loans', f"=ROUND('Asset Quality'!{{c}}{A['gl']}-'Asset Quality'!{{c}}{A['ecl']}-BS!{{c}}{B['lnc']}-BS!{{c}}{B['lc']},1)")
same('Borrowings by instrument equal balance sheet', f"=ROUND('Funding & Capital'!{{c}}{fc.k['tot']}-BS!{{c}}{B['bor']},1)")
ck.row(None, 'CRAR against RHP disclosed % (basis points)', [f"=ROUND(('Funding & Capital'!{c}{fc.k['crar']}-{v})*10000,0)" for c, v in zip(COL, R('0.2432 0.2342 0.2400 0.2432 0.2666'))], NUM)
ck.row(None, 'Outstanding table equals borrowings (Jun-26)', ["=ROUND('Funding & Capital'!C%d-BS!F%d,1)" % (fc.k['yt'], B['bor'])], NUM)

for s in wb.worksheets:
    s.freeze_panes = 'B4'
    s.page_setup.orientation = 'landscape'
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 0
    s.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved', OUT)
