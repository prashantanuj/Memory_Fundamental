"""Social Worth Technologies (Fibe) IPO data collection.
Source: RHP dated 4-Dec-2026 (filed 8-Dec), restated consolidated. Money is typed in Rs million as
printed in the RHP and written in Rs crore (/10). Five-period lists are typed in the RHP's own
order (H1FY27, H1FY26, FY26, FY25, FY24) and re-ordered by R() to FY24..H1FY27."""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'Social Worth Technologies - IPO Data Collection.xlsx')
wb = Workbook()
wb.remove(wb.active)
HDR = PatternFill('solid', fgColor='1F3864')
SEC = PatternFill('solid', fgColor='D9E1F2')
INP = PatternFill('solid', fgColor='FFF2CC')
NUM = '#,##0.0;(#,##0.0);-'
INT = '#,##0;(#,##0);-'
PCT = '0.00%;(0.00%);-'
RS = '#,##0.00'
X = '0.00"x"'
PER = ['FY24', 'FY25', 'FY26', 'H1FY26', 'H1FY27']
COL = 'BCDEF'
N = None


def R(s):
    """'H1FY27 H1FY26 FY26 FY25 FY24' string (RHP order) -> list in FY24..H1FY27 order."""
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
        c = self.ws.cell(self.r, 1, text)
        c.font = F(italic=True, color='595959')
        self.r += 1

    def gap(self):
        self.r += 1


# ---------------- Issue & Valuation (filled first in tab order, formulas point to later tabs)
iv = Sheet('Issue & Valuation', 'Social Worth Technologies (Fibe) - offer and valuation')
pl = Sheet('PL', 'Restated consolidated profit and loss')
bs = Sheet('BS', 'Restated consolidated balance sheet')
cf = Sheet('Cash Flow', 'Restated consolidated cash flow')
rt = Sheet('Ratios', 'Ratios', 'Computed from PL, BS and Loan Book. H1 columns are half-year figures, not annualised, unless stated')
lb = Sheet('Loan Book', 'AUM, disbursement and on-book loans')
aq = Sheet('Asset Quality', 'Stages, provisions, write-offs and guarantee losses')
fc = Sheet('Funding & Capital', 'Borrowings, capital adequacy (subsidiary ESPL) and liquidity')
op = Sheet('Operations', 'Operating metrics')
sh = Sheet('Shareholding', 'Shareholding, offer for sale, board', 'Shares in numbers', (56, 18, 18, 18, 18))
pe = Sheet('Peers', 'Listed peers as given in the RHP', 'Prices of 3-Dec-2026', (40, 12, 16, 12, 12, 12, 10, 10, 10))
ind = Sheet('Industry & Flags', 'Industry data and points to check', 'From the industry report quoted in the RHP, and our own notes', (110, 18))
ck = Sheet('Checks', 'Ties to RHP totals (every difference should be zero)')

# ---------------- PL
pl.head('Rs crore')
pl.sec('Income')
pl.m('il', 'Interest on loans', '6963.74 4395.87 10231.71 7671.97 4721.26')
pl.m('fee', 'Fees and commission income', '3189.35 1657.55 3935.90 3124.01 2268.60')
pl.m('gp', 'Income from guarantee premium', '723.15 814.47 1463.33 1040.77 572.24')
pl.m('ooi', 'Other operating income', '139.15 117.90 214.54 252.65 156.53')
pl.fx('rev', 'Revenue from operations', '={c}{il}+{c}{fee}+{c}{gp}+{c}{ooi}', bold=True)
pl.m('oi', 'Other income', '147.97 68.29 169.21 159.24 82.26')
pl.fx('ti', 'Total income', '={c}{rev}+{c}{oi}', bold=True)
pl.sec('Expenses')
pl.m('fin', 'Finance costs', '2167.75 1213.55 2882.76 1937.13 1244.25')
pl.m('emp', 'Employee benefits expense', '938.43 613.58 1477.35 1105.10 824.96')
pl.m('dep', 'Depreciation and amortisation', '39.31 30.68 65.10 68.21 58.49')
pl.m('oth', 'Other expenses', '2430.07 1537.08 3525.99 2910.37 1795.24')
pl.m('imp', 'Impairment of financial instruments', '2581.36 2009.17 4200.00 4662.32 2521.77')
pl.fx('te', 'Total expenses', '={c}{fin}+{c}{emp}+{c}{dep}+{c}{oth}+{c}{imp}', bold=True)
pl.fx('pbe', 'Profit before exceptional item and tax', '={c}{ti}-{c}{te}', bold=True)
pl.m('exc', 'Exceptional item (perquisite tax paid for the founders)', '- - 333.60 - -')
pl.fx('pbt', 'Profit before tax', '={c}{pbe}-{c}{exc}', bold=True)
pl.m('ctx', 'Current tax', '907.08 422.34 1228.86 541.98 420.81')
pl.m('dtx', 'Deferred tax', '(146.53) (30.66) (273.62) (113.79) (77.11)')
pl.fx('pat', 'Profit after tax', '={c}{pbt}-{c}{ctx}-{c}{dtx}', bold=True)
pl.fx('patx', 'PAT before exceptional item (RHP KPI: exceptional added back gross)', '={c}{pat}+{c}{exc}')
pl.m('oci', 'Other comprehensive income', '(10.64) (2.91) 0.49 (4.13) (7.54)')
pl.row('eps', 'Basic EPS (Rs, adjusted for split and bonus)', R('6.88 4.19 8.60 3.87 3.86'), RS)
pl.row('epsd', 'Diluted EPS (Rs)', R('6.85 3.98 8.05 3.67 3.65'), RS)
pl.gap()
pl.sec('Fees and commission income - break-up (MD&A)')
pl.m('f1', 'Processing fees on co-lending', [1067.40, 1435.34, 1833.93, 821.34, 1543.93])
pl.m('f2', 'Late payment fees and bounce charges', [535.07, 703.73, 834.10, 405.62, 548.55])
pl.m('f3', 'Servicing fees', [467.98, 967.26, 1085.49, 374.23, 935.61])
pl.m('f4', 'Commission income (insurance and others)', [N, 17.68, 182.38, 56.36, 161.26])
pl.fx('f5', 'Other fees (balance, incl. sourcing; FY24 commission not separately given)', '={c}{fee}-SUM({c}{f1}:{c}{f4})')
pl.sec('Impairment - break-up (note 29)')
pl.m('i1', 'Expected credit loss on loans', '593.43 (85.15) 532.97 293.08 556.21')
pl.m('i2', 'Loans written off, net', '970.28 1268.58 2028.73 2328.55 1387.35')
pl.m('i3', 'Expected credit loss on financial guarantee contracts', '214.27 (8.52) 285.84 (18.88) 166.20')
pl.m('i4', 'Loss on guarantees settled (default loss guarantee)', '803.13 834.26 1352.46 2059.57 412.01')
pl.m('i5', 'Expected credit loss on investments', '0.25 - - - -')
pl.sec('Other expenses - break-up (note 31)')
oe = [('Brand and marketing', '1144.94 538.10 1326.59 1157.66 606.51'),
      ('Collection commission', '335.19 336.92 673.84 529.53 318.43'),
      ('Reversal of GST input tax credit', '267.83 189.34 465.14 291.23 204.59'),
      ('Legal and professional fees', '224.92 157.20 371.49 331.93 229.47'),
      ('Information technology', '158.68 120.12 253.54 172.46 128.78'),
      ('Credit bureau cost', '159.24 90.92 204.72 203.18 155.19'),
      ('Bank verification charges', '16.17 19.96 39.77 40.02 54.61'),
      ('Travel', '30.21 19.04 37.43 39.22 33.48'),
      ('CSR', '21.56 11.39 22.78 12.21 1.68'),
      ('Telephone and communications', '11.94 8.77 21.58 16.35 6.46'),
      ('Office expenses', '6.47 8.12 14.99 10.78 10.62'),
      ('Rent and repairs', '4.66 6.97 14.28 6.28 4.22'),
      ('Call centre charges', '6.51 4.26 10.24 8.39 6.77'),
      ('Rates and taxes', '7.20 1.52 9.57 38.15 2.86'),
      ('Auditor remuneration', '4.51 4.10 9.40 7.90 7.40'),
      ('Miscellaneous', '30.04 20.35 50.63 45.08 24.17')]
for i, (lab, s) in enumerate(oe):
    pl.m('o%d' % i, lab, s)

# ---------------- BS
bs.head('Rs crore (as at period end)')
bs.sec('Assets')
bs.m('cash', 'Cash and cash equivalents', '2644.61 2743.13 4352.64 1854.06 992.74')
bs.m('bank', 'Other bank balances', '159.82 485.36 545.49 630.89 453.42')
bs.m('inv', 'Investments', '2750.45 973.27 113.51 750.42 134.01')
bs.m('rec', 'Trade receivables', '463.04 395.84 384.36 180.73 244.74')
bs.m('lnc', 'Loans (net) - non-current', '12763.10 7275.01 10727.65 5130.06 3197.32')
bs.m('lc', 'Loans (net) - current', '46736.05 30491.32 39475.23 25398.56 18358.23')
bs.m('ofa1', 'Other financial assets - non-current', '777.34 428.70 574.46 452.72 184.11')
bs.m('ofa2', 'Other financial assets - current', '4147.92 2643.34 3422.10 2279.46 1946.77')
bs.m('ita', 'Income tax assets (net)', '132.41 382.27 82.44 258.19 49.07')
bs.m('dta', 'Deferred tax assets (net)', '977.18 585.25 827.06 553.61 439.57')
bs.m('ppe', 'Property, plant and equipment', '90.96 60.40 79.47 58.16 45.29')
bs.m('rou', 'Right-of-use assets', '106.83 124.11 131.06 81.29 91.81')
bs.m('gw', 'Goodwill', '12.09 12.09 12.09 12.09 12.09')
bs.m('ia', 'Other intangible assets', '0.18 0.93 0.18 4.36 12.70')
bs.m('onca', 'Other non-current assets', '9.15 2.82 4.41 2.85 1.86')
bs.m('oca', 'Other current assets', '124.24 44.02 75.27 46.17 93.97')
bs.fx('ta', 'Total assets', '=SUM({c}{cash}:{c}{oca})', bold=True)
bs.sec('Equity and liabilities')
bs.m('sc', 'Equity share capital', '155.66 0.31 0.38 0.31 0.30')
bs.m('ie', 'Instruments entirely equity in nature (CCPS)', '7639.50 5494.14 7637.69 5494.14 26.58')
bs.m('ore', 'Other equity', '17444.69 12853.92 14220.04 11565.12 10356.76')
bs.fx('eq', 'Total equity', '={c}{sc}+{c}{ie}+{c}{ore}', bold=True)
bs.m('bnc', 'Borrowings - non-current', '17888.11 12268.83 16704.05 6792.63 4344.89')
bs.m('bc', 'Borrowings - current', '24693.07 13918.80 18829.65 11934.84 9999.57')
bs.fx('bor', 'Total borrowings', '={c}{bnc}+{c}{bc}', bold=True)
bs.m('ll', 'Lease liabilities', '119.98 133.82 143.81 92.28 100.87')
bs.m('tp', 'Trade payables', '1220.58 911.60 763.79 617.89 426.94')
bs.m('ofl', 'Other financial liabilities', '1821.69 857.50 1735.25 1026.46 799.68')
bs.m('ocl', 'Other current liabilities', '644.19 100.33 608.19 82.04 56.20')
bs.m('prov', 'Provisions', '191.65 108.61 140.78 87.91 58.34')
bs.m('itl', 'Income tax liabilities', '76.25 - 23.79 - 87.57')
bs.fx('tl', 'Total liabilities', '={c}{bor}+SUM({c}{ll}:{c}{itl})', bold=True)
bs.fx('tle', 'Total equity and liabilities', '={c}{eq}+{c}{tl}', bold=True)

# ---------------- Cash flow
cf.head('Rs crore')
cf.m('pbt', 'Profit before tax', '3006.44 1650.02 3529.89 1565.51 1356.18')
cf.m('opb', 'Operating profit before working capital changes', '5195.82 3301.96 5949.84 3733.34 3184.66')
cf.m('dloan', 'Increase in loans', '(11468.54) (8853.57) (22131.39) (11430.54) (11700.51)')
cf.m('cfu', 'Cash used in operations', '(6330.70) (5488.95) (16160.45) (7887.11) (9157.41)')
cf.m('tax', 'Income taxes paid', '(904.61) (546.41) (1029.33) (837.54) (309.34)')
cf.fx('cfo', 'Cash flow from operating activities', '={c}{cfu}+{c}{tax}', bold=True)
cf.m('cfi', 'Cash flow from investing activities', '(2516.34) (479.78) 739.94 (536.93) 495.51', bold=True)
cf.m('iss', 'Proceeds from issue of shares and final calls (net of issue expenses)', '1072.53 - 2139.34 5451.02 -')
cf.m('bin', 'Proceeds from borrowings', '16090.73 13632.02 32145.38 16480.58 11615.08')
cf.m('bout', 'Repayment of borrowings', '(9089.45) (6205.20) (15285.67) (11753.11) (2723.06)')
cf.m('lse', 'Lease payments and other interest', '(30.19) (22.61) (50.63) (55.59) (56.68)')
cf.fx('cff', 'Cash flow from financing activities', '=SUM({c}{iss}:{c}{lse})', bold=True)
cf.fx('net', 'Net change in cash', '={c}{cfo}+{c}{cfi}+{c}{cff}', bold=True)
cf.m('op_', 'Opening cash', '4352.64 1854.06 1854.06 992.74 1128.64')
cf.fx('cl', 'Closing cash', '={c}{op_}+{c}{net}', bold=True)

# ---------------- Loan book
lb.head('Rs crore')
lb.sec('AUM (loans up to 180 DPD)')
lb.m('pl_', 'AUM - personal loans', '82554.19 50926.47 66567.62 41939.55 34830.27')
lb.m('pdf', 'AUM - purpose driven financing (checkout finance)', '25984.89 13424.80 19459.77 10739.00 5811.26')
lb.fx('aum', 'Total AUM', '={c}{pl_}+{c}{pdf}', bold=True)
lb.fx('pdfs', 'Purpose driven share of AUM', '={c}{pdf}/{c}{aum}', PCT)
lb.m('onb', 'On-book gross loans', '62301.73 39357.36 52412.03 32137.76 22871.61')
lb.m('off', 'Off-book managed AUM (co-lending)', '46237.35 24993.91 33615.36 20540.80 17769.93')
lb.fx('offs', 'Off-book share of AUM', '={c}{off}/{c}{aum}', PCT)
lb.m('exist', 'AUM from existing customers', '49055.05 31950.00 38993.86 28189.30 22663.84')
lb.row('uns', 'Unsecured share of on-book loans', [N, N, N, N, 0.978], PCT)
lb.sec('Disbursement')
lb.m('dpl', 'Disbursement - personal loans', '82094.42 56911.12 127022.35 96397.58 85402.76')
lb.m('dpdf', 'Disbursement - purpose driven', '25131.80 12146.15 30357.21 17349.74 9525.54')
lb.fx('dis', 'Total disbursement', '={c}{dpl}+{c}{dpdf}', bold=True)
lb.row('cnt', 'Loans disbursed (number)', R('1388411 904611 2018033 1716293 1792028'), INT)
lb.row('ats', 'Average ticket size, overall (Rs)', R('77229.45 76339.19 77986.62 66275.00 52972.55'), INT)
lb.row('atsp', 'Average ticket size, personal loan (Rs)', [53059.43, N, 86547.12, 81101.86, 93682.68], INT)
lb.row('atsd', 'Average ticket size, purpose driven (Rs)', [N, N, 55158.22, 59866.56, 49075.19], INT)
lb.row('ten', 'Average tenor, personal loan (months)', [11, N, 16, 15, 17], INT)

# ---------------- Asset quality
aq.head('Rs crore')
aq.sec('On-book loans by stage (note 11)')
aq.m('s1', 'Gross Stage 1 (0-30 DPD)', '60318.92 38246.78 51137.21 30594.07 21823.01')
aq.m('s2', 'Gross Stage 2 (31-89 DPD)', '1007.99 407.02 643.50 611.95 602.42')
aq.m('s3', 'Gross Stage 3 (90+ DPD)', '974.82 703.56 631.32 931.74 446.18')
aq.fx('gl', 'Gross loans', '={c}{s1}+{c}{s2}+{c}{s3}', bold=True)
aq.m('e1', 'Allowance - Stage 1', '1551.83 901.52 1397.20 699.31 720.14')
aq.m('e2', 'Allowance - Stage 2', '487.59 172.65 315.82 267.09 289.71')
aq.m('e3', 'Allowance - Stage 3', '763.16 516.86 496.13 642.74 306.21')
aq.fx('ecl', 'Total allowance', '={c}{e1}+{c}{e2}+{c}{e3}', bold=True)
aq.fx('g3', 'Gross Stage 3 ratio', '={c}{s3}/{c}{gl}', PCT, True)
aq.fx('n3', 'Net Stage 3 ratio', '=({c}{s3}-{c}{e3})/({c}{gl}-{c}{e3})', PCT, True)
aq.fx('pcr', 'Stage 3 coverage', '={c}{e3}/{c}{s3}', PCT)
aq.fx('g2', 'Gross Stage 2 ratio', '={c}{s2}/{c}{gl}', PCT)
aq.fx('cov1', 'Stage 1 coverage', '={c}{e1}/{c}{s1}', PCT)
aq.fx('ecls', 'Total allowance to gross loans', '={c}{ecl}/{c}{gl}', PCT)
aq.sec('Losses')
aq.m('wo', 'Loans written off, net (on-book)', '970.28 1268.58 2028.73 2328.55 1387.35')
aq.m('glos', 'Loss on guarantees settled (off-book)', '803.13 834.26 1352.46 2059.57 412.01')
aq.row('gloss_pct', 'Guarantee loss to off-book AUM (RHP)', R('0.0174 0.0334 0.0402 0.1003 0.0232'), PCT)
aq.sec('Vintage: 90+ DPD within nine months of origination')
aq.row('v', 'Overall', [0.0345, 0.0266, 0.0184, 0.0184, N], PCT)
aq.row('vp', 'Personal loans', [0.0369, 0.0298, 0.0210, 0.0207, N], PCT)
aq.row('vd', 'Purpose driven', [0.0133, 0.0079, 0.0066, 0.0074, N], PCT)
aq.note('FY26 vintage covers loans given April-December 2025 only. H1FY27 loans have not completed nine months.')
aq.row('ce', 'Collection efficiency', R('0.9942 0.9943 0.9950 0.9896 0.9874'), PCT)

# ---------------- Funding and capital
fc.head('Rs crore')
fc.sec('Borrowings by instrument (note 19; current maturities included)')
fc.m('tlb', 'Term loans from banks', '10572.17 5187.65 8318.30 2408.16 2278.80')
fc.m('tlf', 'Term loans from financial institutions', '7690.65 6324.36 7737.65 5866.85 4577.29')
fc.m('ncd', 'Non-convertible debentures', '19216.39 11357.48 16721.32 7895.77 5408.82')
fc.m('ptc', 'Pass-through certificates', '4862.11 2112.53 2256.61 1311.14 824.77')
fc.m('dem', 'Loans repayable on demand', '0.04 241.95 50.08 501.05 765.83')
fc.m('cp', 'Commercial paper', '- 963.66 249.64 744.50 488.95')
fc.m('cc', 'Credit card dues', '239.82 - 200.10 - -')
fc.fx('tot', 'Total borrowings', '=SUM({c}{tlb}:{c}{cc})', bold=True)
fc.fx('ncds', 'NCD share', '={c}{ncd}/{c}{tot}', PCT)
fc.row('coc', 'Average cost of borrowing as disclosed (H1 not annualised)', R('0.0555 0.0540 0.1063 0.1171 0.1239'), PCT)
fc.sec('Capital adequacy of EarlySalary Services (ESPL); minimum 15%, Tier I 10%')
fc.m('t1', 'Tier I capital', '16922.65 10606.42 14112.35 9339.83 6964.75')
fc.m('t2', 'Tier II capital', '662.49 797.16 1276.79 695.73 720.12')
fc.m('rwa', 'Risk weighted assets', '73274.13 46373.08 62493.81 37661.56 26818.49')
fc.fx('crar', 'CRAR (Tier II capped at 1.25% of RWA, as in the RHP ratio)', '=({c}{t1}+MIN({c}{t2},0.0125*{c}{rwa}))/{c}{rwa}', PCT, True)
fc.fx('tier1', 'Tier I', '={c}{t1}/{c}{rwa}', PCT)
fc.row('lcr', 'Liquidity coverage ratio (minimum 100%)', [N, N, 4.5371, N, 2.9579], PCT)
fc.gap()
fc.head('Borrowings at 31-Oct-2026', ['Sanctioned', 'Outstanding'])
for k, lab, a, b in [('x1', 'Term loans - banks', 21045.00, 10674.82), ('x2', 'Term loans - financial institutions', 16760.00, 7937.87),
                     ('x3', 'NCDs', 24270.00, 21021.39), ('x4', 'Pass-through certificates', 6688.38, 5935.16),
                     ('x5', 'Working capital, OD, CC, car and card', 1347.44, 199.67)]:
    fc.row(k, lab, [a / 10, b / 10])
fc.row('xt', 'Total', ['=SUM(B%d:B%d)' % (fc.k['x1'], fc.k['x5']), '=SUM(C%d:C%d)' % (fc.k['x1'], fc.k['x5'])], bold=True)
fc.note('Coupons: term loans 6.50-13.00%, NCDs 10.30-11.95%, PTCs 9.75-11.30%. Company has no standalone debt; it guarantees ESPL borrowings.')
fc.note('Latest ratings (ESPL): CARE A (Stable)/A1, India Ratings A (Stable), CRISIL A (Stable)/A1, Acuite A+ (Stable)/A1+. Mar-24: CARE BBB+, India Ratings BBB+.')
fc.note('Largest lender 12.10% of borrowings. Contractual borrowing outflow within 12 months at Sep-26: Rs 2,827 cr of Rs 4,700 cr (incl. interest).')

# ---------------- Ratios
rt.head('Ratio')
L, B, P, A, Q, C = lb.k, bs.k, pl.k, aq.k, lb.n, fc.k
rt.sec('Growth (year on year; H1FY27 on H1FY26)')


def growth(label, sheet, row):
    rt.row(None, label, [N, f"={sheet}!C{row}/{sheet}!B{row}-1", f"={sheet}!D{row}/{sheet}!C{row}-1", N,
                         f"={sheet}!F{row}/{sheet}!E{row}-1"], PCT)


growth('AUM', Q, L['aum'])
growth('On-book loans', Q, L['onb'])
growth('Disbursement', Q, L['dis'])
growth('Total income', pl.n, P['ti'])
growth('Profit after tax', pl.n, P['pat'])
rt.sec('On average AUM (basis the RHP uses)')
AV = {'C': '((Q!B{a}+Q!C{a})/2)', 'D': '((Q!C{a}+Q!D{a})/2)', 'F': '((Q!D{a}+Q!F{a})/2)'}


def avg(label, num, den_sheet, den_row, key=None, fmt=PCT):
    """Average-balance ratio for FY25, FY26 and H1FY27 (opening balance for H1FY27 is Mar-26)."""
    prev = {'C': ('B', 'C'), 'D': ('C', 'D'), 'F': ('D', 'F')}
    vals = [N, N, N, N, N]
    for c, (o, cl) in prev.items():
        vals['BCDEF'.index(c)] = f"=({num.format(c=c)})/(({den_sheet}!{o}{den_row}+{den_sheet}!{cl}{den_row})/2)"
    rt.row(key, label, vals, fmt)


PN = pl.n
avg('Interest on loans / average AUM', PN + '!{c}%d' % P['il'], Q, L['aum'])
avg('Finance cost / average AUM', PN + '!{c}%d' % P['fin'], Q, L['aum'])
avg('Fees and commission / average AUM', PN + '!{c}%d' % P['fee'], Q, L['aum'])
avg('Guarantee premium / average AUM', PN + '!{c}%d' % P['gp'], Q, L['aum'])
avg('Net total income / average AUM', f"{PN}!{{c}}{P['ti']}-{PN}!{{c}}{P['fin']}", Q, L['aum'])
avg('Operating expenses (staff + other) / average AUM', f"{PN}!{{c}}{P['emp']}+{PN}!{{c}}{P['oth']}", Q, L['aum'])
avg('Credit cost (impairment) / average AUM', PN + '!{c}%d' % P['imp'], Q, L['aum'])
avg('RoA on average AUM (before exceptional)', PN + '!{c}%d' % P['patx'], Q, L['aum'])
rt.sec('On balance sheet')
avg('Yield on average on-book loans (interest on loans)', PN + '!{c}%d' % P['il'], Q, L['onb'])
avg('Cost of borrowings (finance cost / average borrowings)', PN + '!{c}%d' % P['fin'], bs.n, B['bor'])
avg('Credit cost on average on-book loans (loan ECL + write-offs)', f"{PN}!{{c}}{P['i1']}+{PN}!{{c}}{P['i2']}", Q, L['onb'])
avg('Guarantee loss + ECL on average off-book AUM', f"{PN}!{{c}}{P['i3']}+{PN}!{{c}}{P['i4']}", Q, L['off'])
avg('RoA on average total assets', PN + '!{c}%d' % P['pat'], bs.n, B['ta'])
avg('RoE', PN + '!{c}%d' % P['pat'], bs.n, B['eq'])
avg('RoE before exceptional item', PN + '!{c}%d' % P['patx'], bs.n, B['eq'])
rt.note('H1FY27 column is for six months: multiply by two for an annual view.')
rt.sec('Efficiency, leverage, per share')
rt.row('ci', 'Cost / net total income (staff + other)', [f"=(PL!{c}{P['emp']}+PL!{c}{P['oth']})/(PL!{c}{P['ti']}-PL!{c}{P['fin']})" for c in COL], PCT)
rt.row('lev', 'Borrowings / equity', [f"=BS!{c}{B['bor']}/BS!{c}{B['eq']}" for c in COL], X)
rt.row('ae', 'Total assets / equity', [f"=BS!{c}{B['ta']}/BS!{c}{B['eq']}" for c in COL], X)
rt.row('etr', 'Effective tax rate', [f"=(PL!{c}{P['ctx']}+PL!{c}{P['dtx']})/PL!{c}{P['pbt']}" for c in COL], PCT)
rt.row('nav', 'Net asset value per share as given in the RHP (Rs)', [N, N, 68.00, N, 78.45], RS)

# ---------------- Operations
op.head('Metric')
op.row('uac', 'Unique active customers', R('1608323 1007126 1267379 905595 755804'), INT)
op.row('app', 'Loan applications per month (average)', R('1730019 1359525 1311709 1190986 1084234'), INT)
op.row('auto', 'Loans processed by automated decisioning', R('0.9504 0.9422 0.9500 0.9373 0.9325'), PCT)
op.row('emp', 'Employees (company + subsidiary)', [816, 862, 1149, 1013, 1362], INT)
op.row('mt', 'Merchant touchpoints', [3294, 6571, 10387, 8361, 12749], INT)
op.row('pin', 'Pin codes (personal loans)', [N, N, N, N, 7436], INT)
op.row('clp', 'Co-lending partners', [N, N, N, N, 10], INT)
op.row('rep', 'Repeat rate within 12 months', [0.9070, 0.8392, N, N, N], PCT)

# ---------------- Shareholding
sh.head('Holder (pre-offer, fully diluted, date of RHP)', ['Shares', '% holding', 'OFS shares', 'Cost per share (Rs)'])
hold = [('The Rise Fund III SF Pte. Ltd. (TPG)', 78608800, 11713600, 90.54), ('Norwest Capital, LLC', 45219200, 6738400, 86.13),
        ('Eight Roads Ventures India III LP', 41949747, 6556000, 30.78), ('Piramal Finance Ltd', 22833600, 3558400, 37.62),
        ('Kariba Holdings V Mauritius II', 20000279, 250000, 140.56), ('Social Worth Tech India LLP', 19921600, N, N),
        ('International Finance Corporation', 17948800, N, N), ('Social Worth Technologies ESOP Management Trust', 16097600, N, N),
        ('Chiratae Growth Fund I', 11303200, N, N), ('IDG Ventures India Fund III LLC', 9111967, 2496800, 18.49),
        ('Other public shareholders (incl. the sellers below)', 55017115, N, N)]
first = sh.r
last = first + len(hold) - 1
for name, n, o, c in hold:
    sh.row(None, name, [n, f'=B{sh.r}/B${last + 1}', o, c], INT)
    sh.ws.cell(sh.r - 1, 3).number_format = PCT
    sh.ws.cell(sh.r - 1, 5).number_format = RS
sh.row('tot', 'Total', [f'=SUM(B{first}:B{last})', f'=SUM(C{first}:C{last})', f'=SUM(D{first}:D{last})'], INT, bold=True)
sh.ws.cell(sh.r - 1, 3).number_format = PCT
sh.gap()
sh.head('Sellers inside "other public shareholders"', ['', '', 'OFS shares', 'Cost per share (Rs)'])
f2 = sh.r
for name, o, c in [('Sabre Investment Consultants LLP', 2017600, 77.81), ('Chiratae Trust', 1440800, 17.66),
                   ('Galaxystar Ground Pte. Ltd.', 1312800, 114.37), ('M/s Utkarsh', 1256000, 10.71)]:
    sh.row(None, name, [N, N, o, c], INT)
    sh.ws.cell(sh.r - 1, 5).number_format = RS
sh.row('ofs', 'Total offer for sale (all sellers)', [N, N, f"=D{sh.k['tot']}+SUM(D{f2}:D{sh.r - 1})"], INT, bold=True)
sh.note('No identifiable promoter. The founders are not selling in the offer.')
sh.gap()
sh.head('Board and senior management', ['Role'])
for n, role in [('Ashish Sohan Goyal', 'Chairperson, Executive Director and Group CFO'), ('Akshay Mehrotra', 'Managing Director and Group CEO'),
                ('Hemant Kaul', 'Non-Executive Director'), ('Simit Batra', 'Nominee Director (TPG)'),
                ('Subhasri Sriram', 'Independent Director'), ('Hemant Kamala Jalan', 'Independent Director'),
                ('Raj Dutta', 'Independent Director'), ('Aseem Dhru', 'Independent Director'),
                ('Vimal Saboo', 'CEO of subsidiary ESPL (from Jul-2025)'), ('Anil Kumar Sinha', 'Chief Technology Officer'),
                ('Balakrishnan Narayanan', 'Chief Product and Analytics Officer'), ('Chetan Agarwal', 'Company Secretary and Compliance Officer')]:
    sh.row(None, n, [role])
    sh.ws.merge_cells(start_row=sh.r - 1, start_column=2, end_row=sh.r - 1, end_column=5)

# ---------------- Peers
pe.head('Company', ['Price (Rs)', 'Revenue FY26 (Rs cr)', 'Diluted EPS FY26', 'NAV/share Sep-26', 'P/E (x)', 'P/B (x)', 'RoNW FY26'])
for name, v in [('Bajaj Finance', [1084.90, 81989.5, 30.51, 197.85, 35.56, 5.48, .1835]),
                ('SBI Cards', [562.50, 20707.6, 22.77, 180.45, 24.70, 3.12, .1469]),
                ('Poonawalla Fincorp', [498.95, 6795.7, 6.82, 156.19, 73.16, 3.19, .0585]),
                ('OnEMI Technology Solutions', [328.15, 2209.1, 21.39, 133.48, 15.34, 2.46, .2397]),
                ('Moneyview', [53.84, 3404.3, 1.57, 19.03, 34.29, 2.83, .1171])]:
    pe.row(None, name, v)
    for col, fmt in zip(range(2, 9), [RS, NUM, RS, RS, X, X, PCT]):
        pe.ws.cell(pe.r - 1, col).number_format = fmt
pe.row(None, 'Peer average (RHP)', [N, N, N, N, 36.61, 3.42], X)
pe.gap()
pe.head('Operating comparison, latest', ['AUM Sep-26 (Rs cr)', 'Gross Stage 3', 'Net Stage 3', 'RoA on AUM FY26', 'PCR', 'Borrowings (Rs cr)', 'Equity (Rs cr)'])
for name, v in [('Fibe', [10853.9, .0156, .0034, .0419, .7829, 4258.1, 2524.0]), ('Bajaj Finance', [584623, .0106, .0042, .0417, .60, 501981, 123180]),
                ('SBI Cards', [58376, .0190, .0077, .0384, .598, 47850, 17173]), ('Poonawalla Fincorp', [74008, .0120, .0061, .0113, .4914, 58865, 13755]),
                ('OnEMI', [9317, .0218, .0034, .0505, .8455, 2227, 2377]), ('Moneyview', [23892, .0242, N, N, N, 5588, 3349])]:
    pe.row(None, name, v)
    for col, fmt in zip(range(2, 9), [INT, PCT, PCT, PCT, PCT, INT, INT]):
        pe.ws.cell(pe.r - 1, col).number_format = fmt
pe.note('Definitions differ across companies (RHP note). OnEMI and Moneyview RoA/returns are as the RHP computes them.')

# ---------------- Issue and valuation
w = iv.ws
iv.head('Offer terms', ['Value', 'Source'])


def kv(key, label, val, fmt=None, src=''):
    iv.row(key, label, [val, src], fmt or 'General')
    if fmt:
        iv.ws.cell(iv.r - 1, 3).number_format = 'General'


kv('fv', 'Face value (Rs)', 5, INT, 'RHP')
kv('floor', 'Price band - floor (Rs)', 170, INT, 'Press; price band ad not obtained')
kv('cap', 'Price band - cap (Rs)', 179, INT, 'Press; price band ad not obtained')
kv('lot', 'Lot size (shares)', 83, INT, 'Press')
kv('dates', 'Bid dates', '10-14 December 2026', None, 'Press')
kv('list', 'Allotment / listing', '15 Dec / 17 Dec 2026 (expected)', None, 'Press')
kv('anchor', 'Anchor allocation (Rs cr, at Rs 179)', 424.32, NUM, 'Press')
kv('fresh', 'Fresh issue (Rs cr)', 750, NUM, 'RHP')
kv('ofs', 'Offer for sale (shares)', f"={sh.n}!D{sh.k['ofs']}", INT, 'RHP')
kv('pre', 'Pre-offer shares, fully diluted', f"={sh.n}!B{sh.k['tot']}", INT, 'RHP, incl. ESOP trust')
kv('use', 'Of the fresh issue: into ESPL for lending (Rs cr)', 562.6, NUM, 'RHP; Rs 400 cr FY27, Rs 162.6 cr FY28')
kv('brlm', 'Listing', 'BSE and NSE', None, 'RHP')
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
two('pe1', 'P/E on FY26 reported PAT, post-offer (x)', '={c}{mcap}/PL!$D$%d' % P['pat'], X)
two('pe2', 'P/E on FY26 PAT before exceptional item (x)', '={c}{mcap}/PL!$D$%d' % P['patx'], X)
two('pe3', 'P/E on FY26 basic EPS, as RHP computes (x)', '={c}{px}/PL!$D$%d' % P['eps'], X)
two('pe4', 'P/E on annualised H1FY27 PAT (x)', '={c}{mcap}/(2*PL!$F$%d)' % P['pat'], X)
two('pb0', 'P/BV on Sep-26 NAV per share, pre-offer money (x)', '={c}{px}/Ratios!$F$%d' % rt.k['nav'], X)
two('bvp', 'Sep-26 equity plus gross fresh issue (Rs cr)', '=BS!$F$%d+$B${fresh}' % B['eq'])
two('pb', 'P/BV post-offer (x)', '={c}{mcap}/{c}{bvp}', X)
two('nnpa', 'Net Stage 3 loans Sep-26 (Rs cr)', "=%s!$F$%d-%s!$F$%d" % (aq.n, A['s3'], aq.n, A['e3']))
two('pabv', 'P/ABV post-offer (x)', '={c}{mcap}/({c}{bvp}-{c}{nnpa})', X)
two('paum', 'Market value / AUM Sep-26 (x)', "={c}{mcap}/%s!$F$%d" % (lb.n, L['aum']), X)
iv.note('Offer expenses are not disclosed in the RHP, so book value uses the gross fresh issue. RHP uses face-value-5 shares after split, 399:1 bonus and CCPS conversion.')

# ---------------- Industry and flags
ind.head('Industry (RHP, "Industry Overview")', [''])
for t in ['Retail loan disbursements: Rs 31.5 trn (FY20) to Rs 60.7 trn (FY26), 11.5% CAGR.',
          'Personal loan disbursements: Rs 3.8 trn (FY20) to Rs 11.4 trn (FY26), 20.1% CAGR; projected Rs 22.9-24.9 trn by FY31.',
          'Personal loan AUM: Rs 9.63 trn (FY20) to Rs 23.00 trn (FY26E), 15.6% CAGR.',
          'NBFC personal loans: Rs 2.1 trn to Rs 5.6 trn (FY20-26E), 18.3% CAGR, against 14.8% for banks.',
          'Healthcare checkout finance: Rs 565 bn (FY26) to Rs 1,326-1,452 bn (FY31), 18.6-20.8% CAGR.',
          'Higher education checkout finance: Rs 411 bn (FY26) to Rs 1,053-1,165 bn (FY31), 20.7-23.2% CAGR.',
          'Fibe is described as among the top five digital consumer lenders by AUM (FY25).']:
    ind.row(None, t, [])
ind.gap()
ind.head('NBFC status', [''])
for t in ['Social Worth Technologies is the holding and technology company. It has no borrowings of its own.',
          'Lending is done by the material subsidiary EarlySalary Services Pvt Ltd (ESPL), an RBI-registered NBFC (certificate of 20-Apr-1998), by size in the middle layer (15% CRAR minimum).',
          'The RHP does not show the parent holding an NBFC registration.']:
    ind.row(None, t, [])
ind.gap()
ind.head('Points to check or flag in the note', [''])
for t in ['97.8% of on-book loans are unsecured.',
          'Default loss guarantees on co-lending: losses settled Rs 206 cr in FY25 (10.0% of off-book AUM), Rs 135 cr in FY26, Rs 80 cr in H1FY27. Outstanding guarantee Rs 237 cr.',
          'Credit cost is high: impairment 6.1% of average AUM in FY26 and 10.0% in FY25.',
          'Gross Stage 3 dipped to 1.20% in FY26 from 2.90%, then 1.56% at Sep-26 with loans growing fast; Stage 2 rose to 1.62%.',
          'Loans over 180 DPD are written off and AUM excludes loans over 180 DPD, which keeps reported stage 3 low.',
          'Exceptional charge Rs 33.4 cr in FY26: the company paid the founders perquisite tax on their ESOP exercise.',
          'Adjusted RoE of 14.95% (FY26) adds back the exceptional item without its tax effect; reported RoE is 13.23%.',
          'Cost of borrowing 5.55% shown for H1FY27 is a half-year figure (about 11% annualised).',
          'RBI penalty of Rs 3.2 lakh on ESPL (inspection for FY22, show cause in FY24).',
          'RHP inconsistencies: borrowings/net worth of ESPL shown as 2.51x for FY26 against consolidated 1.63x; lender count given as 47, 43 and 38 in different places; '
          'ESPL total-capital row counts Tier II in full while the CRAR % caps it at 1.25% of RWA (FY26: 24.6% on the row, 23.8% disclosed). '
          'PL cross-sold to checkout customers given as both Rs 140.7 cr and Rs 392.0 cr at Sep-26.',
          'Litigation: 1,247 criminal cases filed by ESPL (Rs 25.9 cr involved); 3 tax matters against the company (Rs 14.8 cr); 6 against ESPL (Rs 7.7 cr).',
          'Corporate guarantee of Rs 3,745 cr given by the company for ESPL borrowings.',
          'No identifiable promoter. Top three investors (TPG, Norwest, Eight Roads) hold 49% pre-offer and are all selling.',
          'Price band, dates, lot and anchor figures are from press reports: confirm against the price band advertisement or final prospectus.',
          'Industry report, abridged and final prospectus are on fibe.in but could not be downloaded by script; the RHP was the only source.']:
    ind.row(None, t, [])
for r in ind.ws.iter_rows(min_row=4, max_col=1):
    r[0].alignment = Alignment(wrap_text=True, vertical='top')

# ---------------- Checks
ck.head('Difference (model less RHP figure)')


def chk(label, ref, rhp, scale=10):
    vals = R(rhp)
    ck.row(None, label, [f"=ROUND({ref.format(c=c)}-{v / scale if scale else v},1)" for c, v in zip(COL, vals)], NUM)


chk('Total income', 'PL!{c}%d' % P['ti'], '11163.36 7054.08 16014.69 12248.64 7800.89')
chk('Total expenses', 'PL!{c}%d' % P['te'], '8156.92 5404.06 12151.20 10683.13 6444.71')
chk('Profit before tax', 'PL!{c}%d' % P['pbt'], '3006.44 1650.02 3529.89 1565.51 1356.18')
chk('Profit after tax', 'PL!{c}%d' % P['pat'], '2245.89 1258.34 2574.65 1137.32 1012.48')
ck.row(None, 'Impairment break-up adds to the total', [f"=ROUND(SUM(PL!{c}{P['i1']}:{c}{P['i5']})-PL!{c}{P['imp']},1)" for c in COL])
ck.row(None, 'Other expense break-up adds to the total', [f"=ROUND(SUM(PL!{c}{P['o0']}:{c}{P['o15']})-PL!{c}{P['oth']},1)" for c in COL])
chk('Total assets', 'BS!{c}%d' % B['ta'], '71895.37 46647.86 60807.42 37693.62 26257.70')
chk('Total equity', 'BS!{c}%d' % B['eq'], '25239.85 18348.37 21858.11 17059.57 10383.64')
chk('Total liabilities', 'BS!{c}%d' % B['tl'], '46655.52 28299.49 38949.31 20634.05 15874.06')
ck.row(None, 'Balance sheet balances', [f"=ROUND(BS!{c}{B['ta']}-BS!{c}{B['tle']},1)" for c in COL])
chk('Cash from operations', "'Cash Flow'!{c}%d" % cf.k['cfo'], '(7235.31) (6035.36) (17189.78) (8724.65) (9466.75)')
chk('Cash from financing', "'Cash Flow'!{c}%d" % cf.k['cff'], '8043.62 7404.21 18948.42 10122.90 8835.34')
chk('Closing cash', "'Cash Flow'!{c}%d" % cf.k['cl'], '2644.61 2743.13 4352.64 1854.06 992.74')
ck.row(None, 'Closing cash equals balance sheet cash', [f"=ROUND('Cash Flow'!{c}{cf.k['cl']}-BS!{c}{B['cash']},1)" for c in COL])
chk('AUM', "'Loan Book'!{c}%d" % L['aum'], '108539.08 64351.27 86027.39 52678.56 40641.54')
ck.row(None, 'On-book plus off-book equals AUM (difference = loans over 180 DPD etc.)', [f"=ROUND('Loan Book'!{c}{L['onb']}+'Loan Book'!{c}{L['off']}-'Loan Book'!{c}{L['aum']},1)" for c in COL])
chk('Gross loans by stage equal on-book loans', "'Asset Quality'!{c}%d" % A['gl'], '62301.73 39357.36 52412.03 32137.76 22871.61')
ck.row(None, 'Gross loans less allowance equals balance sheet loans', [f"=ROUND('Asset Quality'!{c}{A['gl']}-'Asset Quality'!{c}{A['ecl']}-BS!{c}{B['lnc']}-BS!{c}{B['lc']},1)" for c in COL])
ck.row(None, 'Borrowings by instrument equal balance sheet', [f"=ROUND('Funding & Capital'!{c}{C['tot']}-BS!{c}{B['bor']},1)" for c in COL])
ck.row(None, 'Fees break-up: other fees not negative', [f"=IF(PL!{c}{P['f5']}<-0.05,PL!{c}{P['f5']},0)" for c in COL])

ck.row(None, 'CRAR against RHP disclosed % (basis points)', [f"=ROUND(('Funding & Capital'!{c}{C['crar']}-{v})*10000,0)" for c, v in zip(COL, R('0.2400 0.2412 0.2383 0.2605 0.2722'))], NUM)

for s in wb.worksheets:
    s.freeze_panes = 'B4'
    s.page_setup.orientation = 'landscape'
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 0
    s.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved', OUT)
