"""Builds the OnEMI Technology Solutions (Kissht) model (house 9-tab NBFC pattern + IPO Valuation). Rerun regenerates the file.
Actuals: Prospectus dated 5-May-2026 (see 02 Data Collection). Written as of the offer. Rs crore; Ratios tab in Rs million."""
import os
import re
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'OnEMI Technology Solutions - Financial Model.xlsx')

CMP = 171.0
if os.path.exists(OUT):  # carry a manually changed price forward
    v = load_workbook(OUT, read_only=True)['Ratios']['B2'].value
    if isinstance(v, (int, float)):
        CMP = float(v)

YEARS = ['FY24A', 'FY25A', 'FY26E', 'FY27E', 'FY28E', 'FY29E']
COLS = ['B', 'C', 'D', 'E', 'F', 'G']
NAVY = '1F4E78'
HDR = PatternFill('solid', fgColor=NAVY)
SEC = PatternFill('solid', fgColor='DDEBF7')
INFILL = PatternFill('solid', fgColor='FFF2CC')
TOP = Border(top=Side(style='thin'))
NUM = '#,##0.0;(#,##0.0);-'
INT = '#,##0;(#,##0);-'
PCT = '0.00%;(0.00%);-'
X = '0.00"x"'
RS = '#,##0.00'

wb = Workbook()
wb.remove(wb.active)
SHEETS = {}


def font(**kw):
    return Font(name='Arial', size=kw.pop('size', 9), **kw)


class S:
    def __init__(self, name, title, widths=(62, 12, 12, 12, 12, 12, 12)):
        self.name = name
        self.ws = wb.create_sheet(name)
        self.ws.sheet_view.showGridLines = False
        for i, w in enumerate(widths):
            self.ws.column_dimensions['ABCDEFGHIJ'[i]].width = w
        self.ws['A1'] = title
        self.ws['A1'].font = font(size=12, bold=True, color=NAVY)
        self.r = 3
        self.k = {}
        self.pending = []
        SHEETS[name] = self

    def head(self, label, cols=YEARS):
        for i, v in enumerate([label] + list(cols), 1):
            c = self.ws.cell(self.r, i, v)
            c.fill = HDR
            c.font = font(bold=True, color='FFFFFF')
            c.alignment = Alignment(horizontal='left' if i == 1 else 'center', wrap_text=True, vertical='center')
        self.r += 1

    def sec(self, label, n=7):
        for i in range(1, n + 1):
            self.ws.cell(self.r, i).fill = SEC
        self.ws.cell(self.r, 1, label).font = font(bold=True, color=NAVY)
        self.r += 1

    def note(self, text, height=None):
        c = self.ws.cell(self.r, 1, text)
        c.font = font(italic=True, color='595959')
        if height:
            self.ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=7)
            c.alignment = Alignment(wrap_text=True, vertical='top')
            self.ws.row_dimensions[self.r].height = height
        self.r += 1

    def gap(self):
        self.r += 1

    def row(self, key, label, hist=None, fc=None, fmt=NUM, bold=False, cols=COLS):
        """hist: list for the first len(hist) columns; fc: template or list for the rest.
        Templates use [key], [Sheet.key], with ~ for previous column, @n for absolute column n."""
        c = self.ws.cell(self.r, 1, label)
        c.font = font(bold=bold)
        hist = hist if isinstance(hist, (list, str)) else []
        if isinstance(hist, str):
            hist = [hist] * (2 if fc is not None else len(cols))
        vals = list(hist)
        n = len(cols) - len(vals)
        if fc is not None:
            vals += fc if isinstance(fc, list) else [fc] * n
        for i, v in enumerate(vals):
            if v is None:
                continue
            col = cols[i]
            cell = self.ws[f'{col}{self.r}']
            cell.number_format = fmt
            if bold:
                cell.border = TOP
            if isinstance(v, str) and ('[' in v or v.startswith('=')):
                self.pending.append((cell, col, v))
                cell.font = font(bold=bold, color='C00000' if label.startswith('CHECK') else '000000')
            else:
                cell.value = v
                cell.font = font(bold=bold, color='0000FF') if not isinstance(v, str) else font()
                if isinstance(v, (int, float)) and i >= 2 and fc is not None:
                    cell.fill = INFILL
        if key:
            assert key not in self.k, (self.name, key)
            self.k[key] = self.r
        self.r += 1
        return self.r - 1


def resolve():
    pat = re.compile(r"\[(?:([^\].]+)\.)?([A-Za-z0-9_]+)(~)?(?:@([A-Z]))?\]")
    for s in SHEETS.values():
        for cell, col, tmpl in s.pending:
            def sub(m):
                sh, key, prev, absc = m.groups()
                t = SHEETS[sh] if sh else s
                cc = absc or (chr(ord(col) - 1) if prev else col)
                ref = f'{cc}{t.k[key]}'
                if absc:
                    ref = f'${cc}${t.k[key]}'
                if sh:
                    ref = f"'{sh}'!{ref}" if (' ' in sh or '-' in sh) else f'{sh}!{ref}'
                return ref
            f = pat.sub(sub, tmpl)
            cell.value = f if f.startswith('=') else '=' + f


def avg(ref):
    return f'AVERAGE([{ref}~],[{ref}])'


def M(*mn):
    """Rs million as printed in the Prospectus -> Rs crore."""
    return [v / 10 for v in mn]


def yoy(sh, label, key):
    sh.row(None, label, [None, f'[{key}]/[{key}~]-1'], f'[{key}]/[{key}~]-1', PCT)


def same(sh, key, label, tmpl, fmt=NUM, bold=False):
    sh.row(key, label, tmpl, tmpl, fmt, bold)


def g(key):
    return [None, f'[{key}]/[{key}~]-1']


es = S('Executive Summary', 'ONEMI TECHNOLOGY SOLUTIONS LTD (KISSHT) - IPO FINANCIAL MODEL - EXECUTIVE SUMMARY', (62, 14, 14, 14, 14, 14, 14))
rt = S('Ratios', 'ONEMI (KISSHT) - RATIO ANALYSIS')
sp = S('Segment Profile', 'YIELD, FEE, FUNDING AND COST DRIVERS')
pl = S('PL', 'PROFIT AND LOSS (Rs crore)')
bs = S('BS', 'BALANCE SHEET (Rs crore)')
da = S('Disbursement-AUM', 'DISBURSEMENT-LED AUM BUILD (Rs crore)')
nm = S('Nine Months', 'NINE-MONTH VIEW AND IMPLIED FOURTH QUARTER (Rs crore)')
aq = S('Asset Quality', 'ASSET QUALITY (Rs crore) - on-book loans and default loss guarantees')
ca = S('Capital Adequacy', 'CAPITAL ADEQUACY (Rs crore) - Si Creva Capital Services (lending subsidiary)')
iv = S('IPO Valuation', 'IPO TERMS AND VALUATION')


def av(key, fy23):
    """[FY24A, FY25A] averages of a balance in the same tab (FY23 opening typed as a number)."""
    return [f'AVERAGE({fy23},[{key}])', f'AVERAGE([{key}~],[{key}])']


def ratio2(num, key, fy23):
    a, b = av(key, fy23)
    return [f'{num}/{a}', f'{num}/{b}']


# ------------------------------------------------------------------ Disbursement-AUM
da.head('Rs crore')
da.sec('1. Disbursement and AUM roll-forward')
da.row('dis', 'Disbursements (FY26E-29E: input)', M(185311.35, 98577.52), [12300, 17000, 22500, 28500], bold=True)
da.row(None, 'Disbursement growth', ['[dis]/11757.594-1', '[dis]/[dis~]-1'], '[dis]/[dis~]-1', PCT)
da.row('ro', 'Repaid / written off, % of (opening AUM + disbursed)', ['1-[aum]/(1267.928+[dis])', '1-[aum]/([aum~]+[dis])'], [0.579, 0.603, 0.606, 0.608], PCT)
da.row('aum', 'Total AUM (on-book + off-book)', M(26042.75, 40866.38), '([aum~]+[dis])*(1-[ro])', bold=True)
da.row('aumg', 'AUM growth', ['[aum]/1267.928-1', '[aum]/[aum~]-1'], '[aum]/[aum~]-1', PCT)
da.row('avgaum', 'Average AUM (opening-closing)', av('aum', 1267.928), 'AVERAGE([aum~],[aum])')
da.gap()
da.sec('2. Product split')
da.row('a_lap', 'Loan against property AUM (FY26E-29E: input)', M(6.86, 755.14), [440, 1050, 1900, 2900])
da.row('a_pl', 'Personal loan AUM (balance)', ['[aum]-[a_lap]'] * 2, '[aum]-[a_lap]')
same(da, None, 'Loan against property share of AUM', '[a_lap]/[aum]', PCT)
da.gap()
da.sec('3. On-book and off-book split')
da.row('onb', 'On-book share of AUM', ['[gl]/[aum]'] * 2, [0.52, 0.54, 0.56, 0.57], PCT)
da.row('gl', 'Gross on-book loans', M(14752.15, 24745.58), '[aum]*[onb]', bold=True)
da.row('off', 'Off-book AUM (100-0, co-lending, direct assignment)', ['[aum]-[gl]'] * 2, '[aum]-[gl]', bold=True)
da.row('avggl', 'Average on-book loans', av('gl', 450.567), 'AVERAGE([gl~],[gl])')
da.row('avgoff', 'Average off-book AUM', av('off', 817.361), 'AVERAGE([off~],[off])')
da.gap()
da.sec('4. Franchise')
da.row('cus', 'Customers served, cumulative (million)', [8.16, 9.16], [11.6, 13.6, 15.7, 17.9], RS)
da.row('br', 'Loan against property branches', [2, 62], [95, 130, 165, 200], INT)
da.row('emp_n', 'Permanent employees', [676, None], [2050, 2500, 2950, 3400], INT)
da.note('9M FY26: disbursement Rs 8,856 cr, AUM Rs 5,956 cr (+46% over March 2025). FY26E AUM of about Rs 6,900 cr is consistent with the 31-Mar-2026 borrowings of Rs 2,394 cr disclosed in the Prospectus. '
        'Growth then eases to about 38%, 33% and 28%. FY24A disbursement is high because loans then ran for about three months.', 40)

# ------------------------------------------------------------------ Segment Profile
sp.head('Drivers')
sp.sec('1. Income drivers')
sp.row('yld', 'Yield: interest on loans / average on-book loans', ['[PL.il]/[Disbursement-AUM.avggl]'] * 2, [0.420, 0.390, 0.370, 0.360], PCT, bold=True)
sp.row('ss_r', 'Sourcing and servicing fees / average off-book AUM', ['[PL.ss]/[Disbursement-AUM.avgoff]'] * 2, [0.244, 0.225, 0.210, 0.200], PCT)
sp.row('of_r', 'Other fees, insurance and marketing income / average AUM', ['[PL.ofee]/[Disbursement-AUM.avgaum]'] * 2, [0.056, 0.052, 0.050, 0.048], PCT)
sp.row('oi_v', 'Other income, mainly bank deposit interest (Rs crore)', ['[PL.oi]'] * 2, [30, 35, 42, 50])
sp.note('9M FY26 annualised: loan yield 44.3%, sourcing fees 24.4% of off-book AUM, other fees 6.1% of AUM. All are assumed to ease as loans get longer and larger and property loans grow.')
sp.gap()
sp.sec('2. Borrowing and cost')
sp.row('bor_r', 'Borrowings / gross on-book loans', ['[BS.bor]/[Disbursement-AUM.gl]'] * 2, ['2394.403/[Disbursement-AUM.gl]', 0.60, 0.65, 0.68], PCT)
sp.row('cof', 'Cost of borrowings (finance cost / average borrowings)', ratio2('[PL.fc]', 'BS.bor', 387.886), [0.1475, 0.1420, 0.1380, 0.1360], PCT, bold=True)
sp.row(None, 'Spread: loan yield less cost of borrowings', ['[yld]-[cof]'] * 2, '[yld]-[cof]', PCT)
sp.note('FY26E borrowings are the Rs 2,394 cr outstanding at 31-Mar-2026 as disclosed. 9M FY26 cost of borrowings was about 15.4% annualised. The IPO money lowers gearing in FY27E and supports a modest cost benefit.')
sp.gap()
sp.sec('3. Operating cost and tax')
sp.row('opx_r', 'Employee + other expense (excl. guarantee loss) / average AUM', ['([PL.emp]+[PL.oth])/[Disbursement-AUM.avgaum]'] * 2, [0.158, 0.146, 0.136, 0.129], PCT)
sp.row('emp_s', 'Employee share of those two', ['[PL.emp]/([PL.emp]+[PL.oth])'] * 2, [0.29, 0.29, 0.29, 0.29], PCT)
sp.row('dep_v', 'Depreciation and amortisation (Rs crore)', ['[PL.dep]'] * 2, [22, 25, 29, 33])
sp.row('tax_r', 'Effective tax rate', ['[PL.tax]/[PL.pbt]'] * 2, [0.252, 0.252, 0.252, 0.252], PCT)
sp.row('esop_v', 'Share based payment charge, added back to equity (Rs crore)', M(580.45, 377.18), [31, 25, 25, 25])
sp.note('9M FY26 operating cost was 16.6% of average AUM annualised. No guidance is given in the offer documents.')
sp.gap()
sp.sec('4. Balance sheet')
sp.row('inv_r', 'Investments / gross loans', ['[BS.inv]/[Disbursement-AUM.gl]'] * 2, [0.025] * 4, PCT)
sp.row('oa_r', 'Other assets excl. deferred tax / gross loans', ['([BS.oa]-[BS.a_dta])/[Disbursement-AUM.gl]'] * 2, [0.110] * 4, PCT)
sp.row('fa_r', 'Fixed and right-of-use assets and intangibles / gross loans', ['[BS.fa]/[Disbursement-AUM.gl]'] * 2, [0.0170, 0.0140, 0.0120, 0.0105], PCT)
sp.row('ol_r', 'Other liabilities and provisions / gross loans', ['[BS.ol]/[Disbursement-AUM.gl]'] * 2, [0.080] * 4, PCT)

# ------------------------------------------------------------------ PL
pl.head('Rs crore')
pl.sec('1. Interest Income & Expense')
pl.row('il', 'Interest on loans', M(12110.14, 9943.06), '[Segment Profile.yld]*[Disbursement-AUM.avggl]')
same(pl, 'int', 'Total Interest Income', '[il]', bold=True)
yoy(pl, 'Interest Income Growth (%, YoY)', 'int')
pl.row('fc', 'Finance Costs', M(686.39, 1644.02), [f"[Segment Profile.cof]*{avg('BS.bor')}"] * 4, bold=True)
yoy(pl, 'Finance Costs Growth (%, YoY)', 'fc')
same(pl, 'nii', 'Net Interest Income (NII = Interest Income - Finance Costs)', '[int]-[fc]', bold=True)
yoy(pl, 'NII Growth (%, YoY)', 'nii')
pl.gap()
pl.sec('2. Non-Interest & Other Income')
pl.row('ss', 'Sourcing and servicing fees (off-book loans)', M(1639.63, 2381.90), '[Segment Profile.ss_r]*[Disbursement-AUM.avgoff]')
pl.row('ofee', 'Other fees, insurance commission and marketing income', M(2994.69, 1049.69), '[Segment Profile.of_r]*[Disbursement-AUM.avgaum]')
pl.row('oi', 'Other Income', M(258.56, 152.23), '[Segment Profile.oi_v]')
same(pl, 'nonint', 'Total Non-Interest & Other Income', '[ss]+[ofee]+[oi]', bold=True)
yoy(pl, 'Non-Interest & Other Income Growth (%, YoY)', 'nonint')
pl.gap()
same(pl, 'nti', 'Net Total Income (NTI = NII + Non-Interest Income)', '[nii]+[nonint]', bold=True)
yoy(pl, 'Net Total Income Growth (%, YoY)', 'nti')
same(pl, 'ti', 'Memo: Total Income', '[int]+[nonint]')
pl.gap()
pl.sec('3. Operating Expenses')
pl.row('emp', 'Employee Benefits Expense', M(1807.56, 1932.36), '[Segment Profile.opx_r]*[Disbursement-AUM.avgaum]*[Segment Profile.emp_s]')
pl.row('dep', 'Depreciation and Amortisation', M(228.78, 227.02), '[Segment Profile.dep_v]')
pl.row('oth', 'Other Expenses (excl. loss on guarantees)', M(4653.88, 3673.28), '[Segment Profile.opx_r]*[Disbursement-AUM.avgaum]*(1-[Segment Profile.emp_s])')
same(pl, 'opx', 'Total Operating Expenditure', '[emp]+[dep]+[oth]', bold=True)
yoy(pl, 'Operating Expenditure Growth (%, YoY)', 'opx')
same(pl, 'ci', 'Cost to Net Total Income (%)', '[opx]/[nti]', PCT)
same(pl, None, 'Opex / Average AUM (%)', '[opx]/[Disbursement-AUM.avgaum]', PCT)
pl.gap()
same(pl, 'ppop', 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', '[nti]-[opx]', bold=True)
yoy(pl, 'PPOP Growth (%, YoY)', 'ppop')
pl.gap()
pl.row('imp', 'Impairment (credit cost, incl. loss on guarantees)', ['[imp_on]+[imp_off]'] * 2, '[imp_on]+[imp_off]', bold=True)
pl.row('imp_on', '  of which: on-book loans (ECL and write-offs)', M(6211.51, 3268.34), '[Asset Quality.cc_on]*[Disbursement-AUM.avggl]')
pl.row('imp_off', '  of which: default loss guarantees on off-book loans', M(740.49, 619.22), '[Asset Quality.cc_off]*[Disbursement-AUM.avgoff]')
yoy(pl, 'Impairment Growth (%, YoY)', 'imp')
same(pl, None, 'Credit Cost (%) = Impairment / Average AUM', '[imp]/[Disbursement-AUM.avgaum]', PCT)
pl.gap()
same(pl, 'pbt', 'Profit Before Tax (PBT = PPOP - Impairment)', '[ppop]-[imp]', bold=True)
yoy(pl, 'PBT Growth (%, YoY)', 'pbt')
pl.row('pbt_r', 'Memo: Profit Before Tax as reported', M(2674.41, 2162.64))
pl.row(None, 'CHECK: model PBT - reported (rounding only)', ['ROUND([pbt]-[pbt_r],0)'] * 2, None, RS)
pl.row('ctax', 'Current Tax incl. earlier years (forecast: total tax charge)', M(959.90, 397.29), '[tax]')
pl.row('dtax', 'Deferred Tax charge / (credit)', M(-258.39, 159.14), [0, 0, 0, 0])
pl.row('tax', 'Total Tax Expense', ['[ctax]+[dtax]'] * 2, '[pbt]*[Segment Profile.tax_r]', bold=True)
same(pl, None, 'Effective Tax Rate (%)', '[tax]/[pbt]', PCT)
pl.gap()
same(pl, 'pat', 'Profit After Tax (PAT = PBT - Tax)', '[pbt]-[tax]', bold=True)
pl.row('pat_r', 'Memo: Profit After Tax as reported', M(1972.90, 1606.21))
pl.row(None, 'CHECK: model PAT - reported (rounding only)', ['ROUND([pat]-[pat_r],0)'] * 2, None, RS)
pl.row('patg', 'PAT Growth (%, YoY)', ['[pat]/27.667-1', '[pat]/[pat~]-1'], '[pat]/[pat~]-1', PCT)
pl.row('oci', 'Other Comprehensive Income (net of tax)', M(-1.33, -9.20), [0, 0, 0, 0])
same(pl, None, 'Total Comprehensive Income', '[pat]+[oci]', bold=True)
pl.gap()
pl.sec('4. Dividend and Per-Share Data')
pl.row('dps', 'Dividend Per Share (Rs, FV Re 1)', [0, 0], [0, 0, 0, 0], RS)
same(pl, 'divt', 'Equity Dividend for the Year (Rs crore)', '[dps]*[shc]')
same(pl, None, 'Payout Ratio (% of PAT)', '[divt]/[pat]', PCT)
pl.row('shc', 'Period-end shares, fully diluted (crore)', [12.70, 12.56], [12.93663, '12.93663+[IPO Valuation.newsh@B]', '[shc~]', '[shc~]'], RS)
pl.row('shw', 'Weighted average shares (crore)', [12.70, 12.56], [12.93663, '12.93663+[IPO Valuation.newsh@B]*[IPO Valuation.wt@B]', '[shc]', '[shc]'], RS)
pl.row('eps', 'EPS (Rs, diluted)', [15.54, 12.79], '[pat]/[shw]', RS, bold=True)
yoy(pl, 'EPS Growth (%, YoY)', 'eps')
pl.note('FY24A-25A: reported diluted EPS. FY26E: 12.94 crore fully diluted shares (paid-up plus vested options). FY27E onwards adds the 4.97 crore fresh issue.')

# ------------------------------------------------------------------ BS
bs.head('Rs crore')
bs.sec('Liabilities & Equity')
bs.row('sc', 'Equity Share Capital (FV Re 1)', M(47.80, 53.63), [11.877542, '[sc~]+[IPO Valuation.newsh@B]', '[sc~]', '[sc~]'])
bs.row('ccps', 'Instruments entirely equity (preference shares; converted Feb-2026)', M(52.93, 53.16), [0, 0, 0, 0])
bs.row('ore', 'Other equity (premium, reserves, retained earnings)', M(7944.96, 9953.15),
       ['[ore~]+[ccps~]+[sc~]-[sc]+[PL.pat]+[Segment Profile.esop_v]+18.3',
        '[ore~]+[sc~]-[sc]+[PL.pat]+[Segment Profile.esop_v]+[ipo]-[PL.divt]',
        '[ore~]+[PL.pat]+[Segment Profile.esop_v]-[PL.divt]',
        '[ore~]+[PL.pat]+[Segment Profile.esop_v]-[PL.divt]'])
same(bs, 'oe', 'Reserves & Other Equity (incl. preference instruments)', '[ccps]+[ore]', bold=True)
same(bs, 'nw', 'Net Worth', '[sc]+[oe]', bold=True)
bs.row('ipo', 'Memo: IPO fresh issue net of issue costs', [0, 0], [0, '[IPO Valuation.fresh@B]-[IPO Valuation.cost@B]', 0, 0])
bs.gap()
for k, n, h, mar26 in [('b_ncd', 'Debt Securities (non-convertible debentures)', M(3258.11, 5134.15), 1290.435),
                       ('b_cp', 'Commercial Paper', M(0, 0), 14.508),
                       ('b_bank', 'Loans from Banks (term, working capital, overdraft)', M(1229.34, 1942.67), 471.584),
                       ('b_fi', 'Term Loans from Financial Institutions', M(3295.17, 4996.56), 420.052),
                       ('b_ptc', 'Securitisation liabilities (pass-through certificates)', M(60.34, 3002.43), 197.824)]:
    bs.row(k, n, h, [mar26] + [f'[bor]*[{k}@D]/[bor@D]'] * 3)
bs.row('bor', 'Total Borrowings', ['[b_ncd]+[b_cp]+[b_bank]+[b_fi]+[b_ptc]'] * 2, '[Segment Profile.bor_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
for k, n, h in [('l_lease', 'Lease Liabilities', M(517.58, 487.72)), ('l_fin', 'Other Financial Liabilities (incl. guarantee provision)', M(717.88, 497.91)),
                ('l_tp', 'Trade Payables', M(318.38, 521.98)), ('l_prov', 'Provisions', M(63.03, 94.85)),
                ('l_tax', 'Current Tax Liabilities', M(127.64, 80.75)), ('l_non', 'Other Current Liabilities', M(332.09, 192.08))]:
    bs.row(k, n, h, f'[ol]*[{k}@C]/[ol@C]')
bs.row('ol', 'Other Liabilities & Provisions', ['[l_lease]+[l_fin]+[l_tp]+[l_prov]+[l_tax]+[l_non]'] * 2, '[Segment Profile.ol_r]*[Disbursement-AUM.gl]', bold=True)
same(bs, 'tle', 'Total Liabilities & Equity', '[nw]+[bor]+[ol]', bold=True)
bs.gap()
bs.sec('Assets')
same(bs, 'gl', 'Gross Loans (on-book)', '[Disbursement-AUM.gl]')
same(bs, 'less', 'Less: Impairment Loss Allowance (ECL incl. overlay)', '[Asset Quality.ecl]')
same(bs, 'loans', 'Loans (Net Advances, net of ECL)', '[gl]-[less]', bold=True)
bs.row('inv', 'Investments', M(0, 0), '[Segment Profile.inv_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
bs.row('a_ppe', 'Property, Plant & Equipment (incl. right-of-use)', M(556.79, 516.79), '[fa]-[a_int]')
bs.row('a_int', 'Intangible assets (incl. under development)', M(17.08, 60.95), '[a_int~]')
bs.row('fa', 'Fixed Assets (incl. intangibles)', ['[a_ppe]+[a_int]'] * 2, '[Segment Profile.fa_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
for k, n, h in [('a_rec', 'Trade Receivables', M(1624.36, 700.77)), ('a_ofa', 'Other Financial Assets', M(794.23, 1466.60)), ('a_onf', 'Other Non-Financial Assets', M(35.11, 116.26))]:
    bs.row(k, n, h, f'([oa]-[a_dta])*[{k}@C]/([oa@C]-[a_dta@C])')
bs.row('a_dta', 'Deferred Tax Assets', M(1283.35, 1127.30), [145, 150, 155, 160])
bs.row('oa', 'Other Assets', ['[a_rec]+[a_ofa]+[a_onf]+[a_dta]'] * 2, '[Segment Profile.oa_r]*[Disbursement-AUM.gl]+[a_dta]', bold=True)
bs.gap()
bs.row('a_cash', 'Cash and Cash Equivalents', M(2850.37, 1327.23), '[cash]*[a_cash@C]/[cash@C]')
bs.row('a_obb', 'Other Bank Balances', M(331.43, 117.70), '[cash]*[a_obb@C]/[cash@C]')
bs.row('cash', 'Cash & Bank Balances (forecast: balancing item)', ['[a_cash]+[a_obb]'] * 2, '[tle]-[loans]-[inv]-[fa]-[oa]', bold=True)
bs.gap()
same(bs, 'ta', 'Total Assets', '[loans]+[inv]+[fa]+[oa]+[cash]', bold=True)
same(bs, 'iea', 'Interest Earning Assets = Net Loans + Investments', '[loans]+[inv]')
bs.row('ta_r', 'Memo: reported Total Assets', M(17965.25, 27011.04))
bs.row('chk', 'CHECK: Total Assets - Total Liabilities & Equity (must = 0)', 'ROUND([ta]-[tle],2)', 'ROUND([ta]-[tle],2)', RS)
bs.row(None, 'CHECK: model Total Assets - reported (rounding only)', ['ROUND([ta]-[ta_r],0)'] * 2, None, RS)
same(bs, 'liq', 'Liquid assets (cash + investments) / Total Assets', '([cash]+[inv])/[ta]', PCT)
bs.gap()
bs.sec('Per-Share Data')
same(bs, 'shm', 'Period-end shares, fully diluted (crore)', '[PL.shc]', RS)
same(bs, 'bvps', 'Book Value per Share (Rs)', '[nw]/[shm]', RS)
same(bs, 'ns3', 'Net Stage 3 Loans', '[Asset Quality.s3]-[Asset Quality.p3]')
same(bs, 'abvps', 'Adjusted Book Value per Share (Rs, net of net Stage 3)', '([nw]-[ns3])/[shm]', RS)
bs.gap()
bs.sec('Borrowing Mix (% of total borrowings)')
for n, k in [('NCD', 'b_ncd'), ('Bank loans', 'b_bank'), ('Financial institution term loans', 'b_fi'), ('Securitisation', 'b_ptc'), ('Commercial paper', 'b_cp')]:
    same(bs, None, n, f'[{k}]/[bor]', PCT)

# ------------------------------------------------------------------ Asset quality
aq.head('Rs crore')
aq.sec('1. On-book loans')
aq.row('g3r', 'Gross Stage 3 (GNPA) %', ['[s3]/[Disbursement-AUM.gl]'] * 2, [0.0290, 0.0280, 0.0280, 0.0280], PCT)
aq.row('g2r', 'Stage 2 %', ['[s2]/[Disbursement-AUM.gl]'] * 2, [0.0380, 0.0380, 0.0380, 0.0380], PCT)
aq.row('s1', 'Stage 1 gross loans', M(13177.92, 23156.96), '[Disbursement-AUM.gl]-[s2]-[s3]')
aq.row('s2', 'Stage 2 gross loans', M(1457.40, 872.37), '[Disbursement-AUM.gl]*[g2r]')
aq.row('s3', 'Stage 3 gross loans', M(116.83, 716.25), '[Disbursement-AUM.gl]*[g3r]')
aq.row('c1', 'Stage 1 ECL coverage (before overlay)', ['[p1]/[s1]'] * 2, [0.028, 0.028, 0.028, 0.028], PCT)
aq.row('c2', 'Stage 2 ECL coverage (before overlay)', ['[p2]/[s2]'] * 2, [0.610, 0.600, 0.600, 0.600], PCT)
aq.row('c3', 'Stage 3 provision coverage (PCR)', ['[p3]/[s3]'] * 2, [0.850, 0.820, 0.800, 0.800], PCT)
aq.row('ovr', 'Management overlay / (Stage 1 + Stage 2 loans)', ['[ov]/([s1]+[s2])'] * 2, [0.042, 0.038, 0.036, 0.035], PCT)
aq.row('p1', 'ECL - Stage 1', M(1731.95, 646.90), '[s1]*[c1]')
aq.row('p2', 'ECL - Stage 2', M(1082.55, 516.15), '[s2]*[c2]')
aq.row('p3', 'ECL - Stage 3', M(116.83, 655.20), '[s3]*[c3]')
aq.row('ov', 'Management overlay', M(1348.29, 1349.89), '([s1]+[s2])*[ovr]')
same(aq, 'ecl', 'Total ECL', '[p1]+[p2]+[p3]+[ov]', bold=True)
same(aq, 'nnpa', 'Net Stage 3 (NNPA) %', '([s3]-[p3])/([Disbursement-AUM.gl]-[p3])', PCT)
same(aq, None, 'Total ECL / gross loans', '[ecl]/[Disbursement-AUM.gl]', PCT)
aq.gap()
aq.sec('2. Credit cost')
aq.row('cc_on', 'On-book credit cost / average on-book loans', ['[PL.imp_on]/[Disbursement-AUM.avggl]'] * 2, [0.160, 0.145, 0.140, 0.138], PCT)
aq.row('cc_off', 'Guarantee cost / average off-book AUM', ['[PL.imp_off]/[Disbursement-AUM.avgoff]'] * 2, [0.070, 0.065, 0.062, 0.060], PCT)
same(aq, 'cc', 'Total credit cost / average AUM', '[PL.imp]/[Disbursement-AUM.avgaum]', PCT, bold=True)
aq.row('wo', 'Implied net on-book write-off (charge less ECL build)', ['[PL.imp_on]-([ecl]-156.15)', '[PL.imp_on]-([ecl]-[ecl~])'], '[PL.imp_on]-([ecl]-[ecl~])')
aq.note('9M FY26 annualised: on-book credit cost 16.7%, guarantee cost 7.5%, total 12.5% of average AUM (FY25 11.6%). Gross Stage 3 2.90% and PCR 86.9% at Dec-25. '
        'Loss rates are assumed to ease slowly as secured property loans rise; they remain the largest risk to the estimates.', 40)

# ------------------------------------------------------------------ Capital
ca.head('Rs crore')
ca.row('inf', 'Capital infused from the fresh issue', [0, 0], [0, 637.5, 0, 0])
ca.row('t1', 'Tier I capital (FY26E: Dec-25 actual + 60% of Q4 PAT; then opening + 60% of PAT + infusion)', M(4403.94, 6217.20), ['867.002+0.6*([PL.pat]-199.269)', '[t1~]+0.6*[PL.pat]+[inf]', '[t1~]+0.6*[PL.pat]+[inf]', '[t1~]+0.6*[PL.pat]+[inf]'])
ca.row('t2', 'Tier II capital', M(192.82, 0), '[rwa]*0.0075')
ca.row('rwr', 'Risk weighted assets / consolidated total assets', ['[rwa]/[BS.ta]'] * 2, [0.93] * 4, PCT)
ca.row('rwa', 'Risk weighted assets', M(17838.83, 24689.73), '[BS.ta]*[rwr]')
same(ca, 'crar', 'CRAR %', '([t1]+[t2])/[rwa]', PCT, bold=True)
same(ca, None, 'Total assets / net worth (x), group', '[BS.ta]/[BS.nw]', X)
same(ca, None, 'Debt / equity (x), group', '[BS.bor]/[BS.nw]', X)
ca.note('Regulatory minimum CRAR 15% (Tier I 10%). Dec-25 actual 26.7% (Tier I 25.9%). The Prospectus plans Rs 637.5 cr of the fresh issue into Si Creva as Tier I capital in FY27. '
        'Si Creva earned about 50-80% of group profit in the last three periods; 60% is assumed to accrue there. No dividend assumed.', 40)

# ------------------------------------------------------------------ Ratios (Rs million)
rt.ws['A2'] = 'CMP / issue price (Rs) - change here'
rt.ws['A2'].font = font(bold=True)
rt.ws['B2'] = CMP
rt.ws['B2'].font = font(bold=True, color='0000FF')
rt.ws['B2'].fill = INFILL
rt.ws['C2'] = 'Absolute figures on THIS TAB ONLY are in Rs million (Rs crore x 10).'
rt.ws['C2'].font = font(italic=True, color='595959')
rt.r = 3
rt.head('Particulars')


def prior(key, label, tmpl, fmt=PCT, first=None, bold=False):
    rt.row(key, label, [first, tmpl], tmpl, fmt, bold)


PNL = [('r_int', 'Interest Income', '[PL.int]'), ('r_fc', 'Finance Costs', '[PL.fc]'), ('r_nii', 'Net Interest Income', '[PL.nii]'),
       ('r_oin', 'Non-Interest & Other Income', '[PL.nonint]'), ('r_nti', 'Net Total Income', '[PL.nti]'),
       ('r_opx', 'Total Operating Expenditure', '[PL.opx]'), ('r_ppop', 'Pre-Provisioning Operating Profit (PPOP)', '[PL.ppop]'),
       ('r_imp', 'Impairment (Net)', '[PL.imp]'), ('r_pbt', 'Profit Before Tax', '[PL.pbt]'), ('r_tax', 'Tax', '[PL.tax]'),
       ('r_pat', 'Profit After Tax (PAT)', '[PL.pat]')]
BAL = [('r_sc', 'Equity Capital', '[BS.sc]'), ('r_oe', 'Reserves & Other Equity', '[BS.oe]'), ('r_nw', 'Net Worth', '[BS.nw]'),
       ('r_bor', 'Total Borrowings', '[BS.bor]'), ('r_ol', 'Other Liabilities & Provisions', '[BS.ol]'),
       ('r_tle', 'Total Liabilities & Equity', '[BS.tle]'), ('r_loans', 'Advances (Net)', '[BS.loans]'), ('r_inv', 'Investments', '[BS.inv]'),
       ('r_fa', 'Fixed Assets', '[BS.fa]'), ('r_oa', 'Other Assets', '[BS.oa]'), ('r_cash', 'Cash & Bank Balances', '[BS.cash]'),
       ('r_ta', 'Total Assets', '[BS.ta]'), ('r_aum', 'Memo: AUM', '[Disbursement-AUM.aum]'), ('r_dis', 'Memo: Disbursements', '[Disbursement-AUM.dis]')]
rt.sec('Profit & Loss Account (Rs Mn)')
for k, n, f in PNL:
    rt.row(k, n, f + '*10', f + '*10', NUM, k in ('r_nii', 'r_nti', 'r_ppop', 'r_pat'))
rt.gap()
rt.sec('Balance Sheet (Rs Mn)')
for k, n, f in BAL:
    rt.row(k, n, f + '*10', f + '*10', NUM, k in ('r_nw', 'r_tle', 'r_ta'))
rt.gap()
rt.sec('Growth Matrix - P&L (%, YoY)')
for k, n, f in PNL:
    prior(None, n, f'IFERROR(IF([{k}~]<=0,"n/m",[{k}]/[{k}~]-1),"n/m")')
rt.gap()
rt.sec('Growth Matrix - Balance Sheet (%, YoY)')
for k, n, f in BAL:
    prior(None, n, f'IFERROR(IF(ABS([{k}]/[{k}~]-1)>4,"n/m",[{k}]/[{k}~]-1),"n/m")')
rt.gap()
rt.sec('Asset Quality')
for n, f, fm in [('Gross Stage 3 / GNPA (%)', '[Asset Quality.g3r]', PCT), ('Net Stage 3 / NNPA (%)', '[Asset Quality.nnpa]', PCT),
                 ('Stage 2 (%)', '[Asset Quality.g2r]', PCT), ('Provision Coverage Ratio, PCR (%)', '[Asset Quality.c3]', PCT),
                 ('Stage-3 ECL Provision (Rs Mn)', '[Asset Quality.p3]*10', NUM), ('Credit Cost (% of average AUM)', '[Asset Quality.cc]', PCT)]:
    rt.row(None, n, f, f, fm)
rt.gap()
rt.sec('Yields / Costs / Margins')
rt.row('r_ya', 'Yield on Advances (% , loan interest / average net advances)', ['="n/m"', '[PL.il]/AVERAGE([BS.loans~],[BS.loans])'], f"[PL.il]/{avg('BS.loans')}", PCT)
rt.row('r_cof', 'Cost of Funds (%, finance cost / average borrowings)', ratio2('[PL.fc]', 'BS.bor', 387.886), f"[PL.fc]/{avg('BS.bor')}", PCT)
same(rt, None, 'Spread (%) = Yield on Advances - Cost of Funds', 'IFERROR([r_ya]-[r_cof],"n/m")', PCT)
rt.row('r_nim', 'NIM (%) = NII / average Interest Earning Assets', ['="n/m"', '[PL.nii]/AVERAGE([BS.iea~],[BS.iea])'], f"[PL.nii]/{avg('BS.iea')}", PCT)
rt.row(None, 'NTI / average Total Assets (%)', ratio2('[PL.nti]', 'BS.ta', 1275.2), f"[PL.nti]/{avg('BS.ta')}", PCT)
for n, f in [('On AUM: Total income / average AUM (%)', '[PL.ti]/[Disbursement-AUM.avgaum]'),
             ('On AUM: Net total income / average AUM (%)', '[PL.nti]/[Disbursement-AUM.avgaum]'),
             ('On AUM: RoA on average AUM (%)', '[PL.pat]/[Disbursement-AUM.avgaum]')]:
    same(rt, None, n, f, PCT)
rt.note('FY24A yield and NIM on year-end averages are not meaningful: loans then ran for about three months and FY23 closing loans were very small.')
rt.gap()
rt.sec('Other Operating Indicators')
for n, f, fm in [('Cost to Net Total Income (%)', '[PL.ci]', PCT), ('Opex / average AUM (%)', '[PL.opx]/[Disbursement-AUM.avgaum]', PCT),
                 ('Interest Income / Total Income (%)', '[PL.int]/[PL.ti]', PCT), ('Non-Interest Income / Net Total Income (%)', '[PL.nonint]/[PL.nti]', PCT),
                 ('Debt-Equity Ratio (x)', '[r_bor]/[r_nw]', X), ('Leverage (x) = Total Assets / Net Worth', '[r_ta]/[r_nw]', X)]:
    same(rt, None, n, f, fm)
rt.gap()
rt.sec('Capital Adequacy')
for n, f, fm in [('CRAR (%)', '[Capital Adequacy.crar]', PCT), ('Tier I (%)', '[Capital Adequacy.t1]/[Capital Adequacy.rwa]', PCT),
                 ('RWA / Total Assets (x)', '[Capital Adequacy.rwr]', X)]:
    same(rt, None, n, f, fm)
rt.gap()
rt.sec('Valuation Table')
same(rt, None, 'Net Profit (Rs Mn)', '[r_pat]')
same(rt, None, 'Shares in Issue, fully diluted (Mn, FV Re 1)', '[PL.shc]*10')
same(rt, 'r_eps', 'EPS (Rs)', '[PL.eps]', RS)
prior(None, 'EPS Growth (%)', '[r_eps]/[r_eps~]-1')
same(rt, 'r_pe', 'P/E (x)', '$B$2/[r_eps]', X)
same(rt, 'r_bv', 'Book Value per Share (Rs)', '[BS.bvps]', RS)
same(rt, 'r_pb', 'P/BV (x)', '$B$2/[r_bv]', X)
same(rt, 'r_abv', 'Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', '[BS.abvps]', RS)
same(rt, 'r_pabv', 'P/ABV (x)', '$B$2/[r_abv]', X)
rt.row('r_roaa', 'ROAA (%) = PAT / average Total Assets', ratio2('[PL.pat]', 'BS.ta', 1275.2), f"[PL.pat]/{avg('BS.ta')}", PCT)
rt.row('r_roae', 'ROAE (%) = PAT / average Net Worth', ratio2('[PL.pat]', 'BS.nw', 566.234), f"[PL.pat]/{avg('BS.nw')}", PCT)
same(rt, 'r_dps', 'Dividend Per Share (Rs)', '[PL.dps]', RS)
same(rt, None, 'Dividend Yield (%)', '[r_dps]/$B$2', PCT)
same(rt, None, 'Market cap at price in B2 (Rs crore, post-issue diluted shares)', '$B$2*[PL.shc@G]')
rt.note('Multiples use the price in B2. FY24A-26E use pre-issue book and shares; FY27E onwards include the IPO proceeds.')
rt.gap()
rt.sec('Du Pont Decomposition (% of average Total Assets)')


def dp(key, label, num, bold=False):
    rt.row(key, label, ratio2(num, 'BS.ta', 1275.2), f"{num}/{avg('BS.ta')}", PCT, bold)


dp('d_int', 'Yield on Assets (Interest Income)', '[PL.int]')
dp('d_fc', 'Less: Cost of Funds (Finance Costs)', '[PL.fc]')
same(rt, 'd_nim', 'Net Interest Margin', '[d_int]-[d_fc]', PCT, True)
dp('d_oth', 'Add: Non-Interest & Other Income', '[PL.nonint]')
dp('d_opx', 'Less: Operating Expenses', '[PL.opx]')
dp('d_imp', 'Less: Impairment / Credit Cost', '[PL.imp]')
same(rt, 'd_pbt', 'PBT Margin', '[d_nim]+[d_oth]-[d_opx]-[d_imp]', PCT, True)
dp('d_tax', 'Less: Tax', '[PL.tax]')
same(rt, 'roa', 'ROAA', '[d_pbt]-[d_tax]', PCT, True)
rt.row('lev', 'Leverage / Equity Multiplier (x)', ['AVERAGE(1275.2,[BS.ta])/AVERAGE(566.234,[BS.nw])', f"{avg('BS.ta')}/{avg('BS.nw')}"], f"{avg('BS.ta')}/{avg('BS.nw')}", X)
same(rt, 'roe', 'ROAE (%) = ROAA x Leverage', '[roa]*[lev]', PCT, True)

# ------------------------------------------------------------------ IPO valuation
iv.head('Offer', ['Value'])


def one(key, label, val, fmt=NUM, bold=False):
    isf = isinstance(val, str) and '[' in val
    iv.row(key, label, [val], None, fmt, bold, cols=['B'])
    if not isf:
        iv.ws[f'B{iv.k[key]}'].fill = INFILL


one('floor', 'Floor price (Rs)', 162, RS)
one('cap', 'Cap price (Rs)', 171, RS)
one('price', 'Offer price (Rs)', 171, RS)
one('fresh', 'Fresh issue (Rs crore)', 850)
one('cost', 'Issue costs borne by company (Rs crore)', 55.9)
one('newsh', 'New shares (crore)', '[fresh]/[price]', RS)
one('wt', 'Fraction of FY27 the new shares are outstanding (listed 8-May-2026)', 0.90, RS)
one('ofs', 'Offer for sale (Rs crore, at price)', '0.4439788*[price]')
one('mcap', 'Post-issue market cap at price, fully diluted (Rs crore)', '[price]*[PL.shc@E]', bold=True)
iv.gap()
for label, px in [('Multiples at floor Rs 162', 'floor'), ('Multiples at cap Rs 171', 'cap')]:
    iv.head(label, ['FY25A', 'FY26E', 'FY27E', 'FY28E'])
    for n in ['P/E (post-issue market cap / PAT)', 'P/BV', 'P/ABV']:
        cells = []
        for src in ['C', 'D', 'E', 'F']:
            sh_at = f'(12.93663+[fresh@B]/[{px}@B])'
            if n.startswith('P/E'):
                cells.append(f'[{px}@B]*{sh_at}/[PL.pat@{src}]')
            else:
                less = '' if n == 'P/BV' else f'-[BS.ns3@{src}]'
                add = '+[fresh@B]-[cost@B]' if src in 'CD' else ''
                cells.append(f'[{px}@B]*{sh_at}/([BS.nw@{src}]{less}{add})')
        iv.row(None, n, cells, None, X, cols=['B', 'C', 'D', 'E'])
    iv.gap()
iv.note('FY25A and FY26E P/BV and P/ABV are pro forma: year-end net worth plus the net fresh issue, on post-issue diluted shares.')
iv.gap()
iv.head('Implied value per share on FY28E adjusted book', ['P/ABV (x)', 'Value (Rs)', 'vs offer price'])
for m in [1.0, 1.25, 1.5, 1.75, 2.0, 2.5]:
    r = iv.r
    iv.row(None, f'At {m:.2f}x', [m, '=B%d*%s' % (r, '[BS.abvps@F]'), '=C%d/%s-1' % (r, '[cap@B]')], None, X, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = RS
    iv.ws[f'D{r}'].number_format = PCT
iv.note('A sensitivity only; no target price or recommendation is set in this model.')
iv.gap()
iv.head('Sensitivity of FY28E PAT', ['PAT change (Rs cr)', '% of FY28E PAT', 'RoE change'])
for n, f in [('Loan yield +100 bp', '0.01*[Disbursement-AUM.avggl@F]'), ('Sourcing fee rate -100 bp', '-0.01*[Disbursement-AUM.avgoff@F]'),
             ('Cost of borrowings +50 bp', '-0.005*AVERAGE([BS.bor@E],[BS.bor@F])'), ('Credit cost +100 bp of average AUM', '-0.01*[Disbursement-AUM.avgaum@F]'),
             ('Opex ratio +50 bp of average AUM', '-0.005*[Disbursement-AUM.avgaum@F]')]:
    r = iv.r
    iv.row(None, n, ['=%s*(1-[Segment Profile.tax_r@F])' % f, '=B%d/[PL.pat@F]' % r, '=B%d/AVERAGE([BS.nw@E],[BS.nw@F])' % r], None, NUM, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = PCT
    iv.ws[f'D{r}'].number_format = PCT

# ------------------------------------------------------------------ Nine months
NC = ['B', 'C', 'D', 'E']
nm.head('Rs crore', ['FY25A', '9M FY26A', 'Q4FY26E (implied)', 'FY26E'])
for k, n, src, v in [('il', 'Interest on loans', '[PL.il@{y}]', 916.082), ('oin', 'Fees and other income', '[PL.nonint@{y}]', 667.846),
                     ('fc', 'Finance costs', '[PL.fc@{y}]', 205.745), ('opx', 'Operating expenses', '[PL.opx@{y}]', 639.966),
                     ('imp', 'Impairment incl. loss on guarantees', '[PL.imp@{y}]', 471.776), ('tax', 'Tax', '[PL.tax@{y}]', 67.173)]:
    r = nm.r
    nm.row(k, n, [src.format(y='C'), v, '=E%d-C%d' % (r, r), src.format(y='D')], None, NUM, cols=NC)
nm.row('ppop', 'PPOP', ['[il]+[oin]-[fc]-[opx]'] * 4, None, NUM, True, cols=NC)
nm.row('pat', 'Profit after tax', ['[ppop]-[imp]-[tax]'] * 4, None, NUM, True, cols=NC)
nm.gap()
r = nm.r
nm.row('dis', 'Disbursements', ['[Disbursement-AUM.dis@C]', 8855.952, '=E%d-C%d' % (r, r), '[Disbursement-AUM.dis@D]'], None, NUM, cols=NC)
nm.row('aum', 'AUM (closing)', ['[Disbursement-AUM.aum@C]', 5955.753, '[Disbursement-AUM.aum@D]', '[Disbursement-AUM.aum@D]'], None, NUM, cols=NC)
nm.row('avg', 'Average AUM', ['[Disbursement-AUM.avgaum@C]', '([aum@B]+[aum])/2', '([aum@C]+[aum])/2', '[Disbursement-AUM.avgaum@D]'], None, NUM, cols=NC)
for n, key in [('Loan interest / average AUM (annualised)', 'il'), ('Opex / average AUM (annualised)', 'opx'),
               ('Credit cost / average AUM (annualised)', 'imp'), ('PAT / average AUM (annualised)', 'pat')]:
    nm.row(None, n, [f'[{key}]/[avg]', f'4/3*[{key}]/[avg]', f'4*[{key}]/[avg]', f'[{key}]/[avg]'], None, PCT, cols=NC)
nm.note('Q4FY26E is the FY26E estimate less the 9M actual; use it to judge whether the full-year estimate is realistic. The Prospectus gives no 9M FY25 comparative.')

# ------------------------------------------------------------------ Executive summary
es.ws.merge_cells('A2:G2')
es.ws['A2'] = 'Written as of the offer, from the Prospectus dated 5-May-2026. FY24A-FY25A are restated actuals; FY26E-FY29E are our estimates (9M FY26 is actual). The company gives no guidance.'
es.ws['A2'].font = font(italic=True, color='595959')
es.r = 4
es.sec('1. Snapshot')
for a, b in [('Business', 'Digital consumer lender (Kissht): unsecured personal loans and, from FY24, loans against property, through the NBFC subsidiary Si Creva and seven lending partners'),
             ('Franchise', '6.4 crore registered users, 1.1 crore customers, 82 property-loan branches (Dec-25)'),
             ('AUM', 'Rs 5,956 cr at Dec-25, +46% over Mar-25; 49% off the balance sheet; personal loans 94%'),
             ('Asset quality', 'Gross Stage 3 2.90%, net 0.38% (company basis), PCR 87% (Dec-25)'),
             ('Capital / rating', 'Subsidiary CRAR 26.7%; CRISIL, India Ratings and Acuite A- (Stable)'),
             ('Ownership', 'Promoters Ranvir Singh and Krishnan Vishwanathan 32.3% pre-offer; Ammar, Vertex, Ventureast, Endiya and Sistema Asia funds'),
             ('Offer', 'Rs 162-171; fresh Rs 850 cr + offer for sale Rs 76 cr; 30 April to 5 May 2026')]:
    es.ws.cell(es.r, 1, a).font = font(bold=True)
    es.ws.merge_cells(start_row=es.r, start_column=2, end_row=es.r, end_column=7)
    c = es.ws.cell(es.r, 2, b)
    c.font = font()
    c.alignment = Alignment(wrap_text=True, vertical='top')
    es.ws.row_dimensions[es.r].height = 26
    es.r += 1
es.gap()
es.head('2. Output summary (live-linked, Rs crore)')
for n, src, fmt in [('AUM', 'Disbursement-AUM.aum', NUM), ('AUM growth', 'Disbursement-AUM.aumg', PCT), ('Disbursements', 'Disbursement-AUM.dis', NUM),
                    ('Net interest income', 'PL.nii', NUM), ('Non-interest income', 'PL.nonint', NUM), ('PPOP', 'PL.ppop', NUM), ('Credit cost', 'PL.imp', NUM), ('Profit after tax', 'PL.pat', NUM), ('Net worth', 'BS.nw', NUM),
                    ('NIM (on average interest earning assets)', 'Ratios.r_nim', PCT), ('Credit cost (on average AUM)', 'Asset Quality.cc', PCT), ('RoA', 'Ratios.roa', PCT), ('RoE', 'Ratios.roe', PCT),
                    ('Gross Stage 3', 'Asset Quality.g3r', PCT), ('CRAR (subsidiary)', 'Capital Adequacy.crar', PCT), ('EPS (Rs)', 'PL.eps', RS), ('BVPS (Rs)', 'BS.bvps', RS),
                    ('P/E at offer price (x)', 'Ratios.r_pe', X), ('P/BV at offer price (x)', 'Ratios.r_pb', X), ('P/ABV at offer price (x)', 'Ratios.r_pabv', X)]:
    es.row(None, n, f'[{src}]', f'[{src}]', fmt)
es.row(None, 'CHECK: balance sheet difference', '[BS.chk]', '[BS.chk]', RS)
es.note('Yellow cells on the driver tabs are forecast inputs. FY24A-26E multiples use pre-issue figures.')

resolve()
for ws in wb.worksheets:
    ws.freeze_panes = 'B4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved', OUT)
