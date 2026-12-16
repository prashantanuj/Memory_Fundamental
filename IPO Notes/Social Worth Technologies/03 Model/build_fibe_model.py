"""Builds the Social Worth Technologies (Fibe) model (house 9-tab NBFC pattern + IPO Valuation). Rerun regenerates the file.
Source of actuals: RHP dated 4-Dec-2026 (see ..\\02 Data Collection). Rs crore; Ratios tab in Rs million."""
import os
import re
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'Social Worth Technologies - Financial Model.xlsx')

CMP = 179.0
if os.path.exists(OUT):  # carry a manually changed price forward
    v = load_workbook(OUT, read_only=True)['Ratios']['B2'].value
    if isinstance(v, (int, float)):
        CMP = float(v)

YEARS = ['FY24A', 'FY25A', 'FY26A', 'FY27E', 'FY28E', 'FY29E']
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
            hist = [hist] * (3 if fc is not None else len(cols))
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
                if isinstance(v, (int, float)) and i >= 3 and fc is not None:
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
    """Rs million as printed in the RHP -> Rs crore."""
    return [v / 10 for v in mn]


def yoy(sh, label, key):
    sh.row(None, label, [None, f'[{key}]/[{key}~]-1', f'[{key}]/[{key}~]-1'], f'[{key}]/[{key}~]-1', PCT)


def same(sh, key, label, tmpl, fmt=NUM, bold=False):
    sh.row(key, label, tmpl, tmpl, fmt, bold)


def g(key):
    t = f'[{key}]/[{key}~]-1'
    return [None, t, t]


es = S('Executive Summary', 'SOCIAL WORTH TECHNOLOGIES LTD (FIBE) - IPO FINANCIAL MODEL - EXECUTIVE SUMMARY', (62, 14, 14, 14, 14, 14, 14))
rt = S('Ratios', 'SOCIAL WORTH (FIBE) - RATIO ANALYSIS')
sp = S('Segment Profile', 'YIELD, FEE, FUNDING AND COST DRIVERS')
pl = S('PL', 'PROFIT AND LOSS (Rs crore)')
bs = S('BS', 'BALANCE SHEET (Rs crore)')
da = S('Disbursement-AUM', 'DISBURSEMENT-LED AUM BUILD (Rs crore)')
hy = S('Half-Yearly', 'HALF-YEARLY VIEW (Rs crore) - the RHP gives half-years, not quarters')
aq = S('Asset Quality', 'ASSET QUALITY (Rs crore) - on-book loans and co-lending guarantees')
ca = S('Capital Adequacy', 'CAPITAL ADEQUACY (Rs crore) - EarlySalary Services (lending subsidiary)')
iv = S('IPO Valuation', 'IPO TERMS AND VALUATION')
SEG = [('p', 'Personal loans'), ('d', 'Purpose driven (checkout) finance')]

# ------------------------------------------------------------------ Disbursement-AUM
da.head('Rs crore')
da.sec('1. Disbursements (FY27E-29E: input)')
dis_h = {'p': M(85402.76, 96397.58, 127022.35), 'd': M(9525.54, 17349.74, 30357.21)}
dis_f = {'p': [18000, 23500, 29500], 'd': [5500, 7300, 9300]}
for k, n in SEG:
    da.row('d_' + k, f'{n} - disbursements', dis_h[k], dis_f[k])
    da.row(None, f'{n} - disbursement growth', g('d_' + k), f'[d_{k}]/[d_{k}~]-1', PCT)
same(da, 'dis', 'Total disbursements', '[d_p]+[d_d]', bold=True)
yoy(da, 'Total disbursement growth', 'dis')
da.gap()
da.sec('2. AUM roll-forward: (opening + disbursement) less repayments and write-offs')
aum_h = {'p': M(34830.27, 41939.55, 66567.62), 'd': M(5811.26, 10739.00, 19459.77)}
runoff = {'p': [0.605, 0.610, 0.610], 'd': [0.557, 0.570, 0.570]}
for k, n in SEG:
    t = f'1-[a_{k}]/([a_{k}~]+[d_{k}])'
    da.row('ro_' + k, f'{n} - repaid / written off, % of (opening + disbursed)', [None, t, t], runoff[k], PCT)
    da.row('a_' + k, f'{n} - closing AUM', aum_h[k], f'([a_{k}~]+[d_{k}])*(1-[ro_{k}])')
same(da, 'aum', 'Total AUM (on-book + off-book)', '[a_p]+[a_d]', bold=True)
da.row('aumg', 'AUM growth', g('aum'), '[aum]/[aum~]-1', PCT)
da.row('avgaum', 'Average AUM (opening-closing)', [3015.2, avg('aum'), avg('aum')], avg('aum'))
same(da, None, 'Purpose driven share of AUM', '[a_d]/[aum]', PCT)
da.gap()
da.sec('3. On-book and co-lending split')
da.row('onb', 'On-book share of AUM', ['[gl]/[aum]'] * 3, [0.58, 0.58, 0.59], PCT)
da.row('gl', 'Gross on-book loans', M(22871.61, 32137.76, 52412.03), '[aum]*[onb]', bold=True)
da.row('off', 'Off-book (co-lending) AUM', ['[aum]-[gl]'] * 3, '[aum]-[gl]', bold=True)
da.row('avggl', 'Average on-book loans', [None, avg('gl'), avg('gl')], avg('gl'))
da.row('avgoff', 'Average off-book AUM', [None, avg('off'), avg('off')], avg('off'))
da.gap()
da.sec('4. Franchise')
da.row('mt', 'Merchant touchpoints', [3294, 6571, 10387], [14500, 17500, 20500], INT)
da.row('uac', 'Unique active customers (lakh)', [7.56, 9.06, 12.67], [18.5, 23.5, 29.0])
da.row('emp_n', 'Employees', [816, 862, 1149], [1550, 1850, 2150], INT)
da.note('FY24A average AUM is derived from the RHP operating-cost ratio (FY23 AUM is not given). H1FY27: disbursement Rs 10,723 cr (+55% YoY), AUM Rs 10,854 cr (+69% YoY). '
        'FY27E AUM growth of about 51% allows for a slower second half; growth then eases to 35% and 29% as the base rises.', 40)

# ------------------------------------------------------------------ Segment Profile
sp.head('Drivers')
sp.sec('1. Income drivers')
sp.row('yld', 'Yield: interest on loans / average on-book loans', [None, '[PL.il]/[Disbursement-AUM.avggl]', '[PL.il]/[Disbursement-AUM.avggl]'], [0.2400, 0.2350, 0.2300], PCT, bold=True)
sp.row('fee_r', 'Fees and commission / average total AUM', ['[PL.fee]/[Disbursement-AUM.avgaum]'] * 3, [0.0630, 0.0600, 0.0580], PCT)
sp.row('gp_r', 'Guarantee premium / average off-book AUM', [None, '[PL.gp]/[Disbursement-AUM.avgoff]', '[PL.gp]/[Disbursement-AUM.avgoff]'], [0.0380, 0.0380, 0.0380], PCT)
sp.row('ooi_v', 'Other operating income (Rs crore)', '[PL.ooi]', [30, 38, 46])
sp.row('oi_v', 'Other income, mainly fund gains (Rs crore)', '[PL.oi]', [28, 30, 32])
sp.note('H1FY27 annualised: loan yield 24.3%, fees 6.56% of AUM, guarantee premium 3.6% of off-book AUM. Fees are assumed to ease as a ratio as scale and ticket size rise.')
sp.gap()
sp.sec('2. Borrowing and cost')
sp.row('bor_r', 'Borrowings / gross on-book loans', '[BS.bor]/[Disbursement-AUM.gl]', [0.68, 0.69, 0.705], PCT)
sp.row('mx_ncd', 'NCD + CP share of borrowings', '([BS.b_ncd]+[BS.b_cp])/[BS.bor]', [0.45, 0.45, 0.45], PCT)
sp.row('mx_ptc', 'Pass-through certificates share', '[BS.b_ptc]/[BS.bor]', [0.11, 0.11, 0.11], PCT)
sp.row('cof', 'Cost of borrowings (finance cost / average borrowings)', [None, f"[PL.fc]/{avg('BS.bor')}", f"[PL.fc]/{avg('BS.bor')}"], [0.1090, 0.1070, 0.1060], PCT, bold=True)
sp.row(None, 'Spread: loan yield less cost of borrowings', [None, '[yld]-[cof]', '[yld]-[cof]'], '[yld]-[cof]', PCT)
sp.note('H1FY27 annualised cost of borrowings about 11.1% (5.55% for the half as disclosed); FY26 10.63%. A small benefit from the rating upgrade is assumed.')
sp.gap()
sp.sec('3. Operating cost and tax')
sp.row('opx_r', 'Employee + other expense / average total AUM (RHP basis)', '([PL.emp]+[PL.oth])/[Disbursement-AUM.avgaum]', [0.0685, 0.0650, 0.0620], PCT)
sp.row('emp_s', 'Employee share of those two', '[PL.emp]/([PL.emp]+[PL.oth])', [0.28, 0.28, 0.28], PCT)
sp.row('dep_v', 'Depreciation and amortisation (Rs crore)', '[PL.dep]', [8.0, 9.5, 11.0])
sp.row('tax_r', 'Effective tax rate', '[PL.tax]/[PL.pbt]', [0.253, 0.253, 0.253], PCT)
sp.note('Operating cost ratio was 8.61% in FY25, 7.21% in FY26 and about 6.9% annualised in H1FY27. No guidance is given in the offer documents.')
sp.gap()
sp.sec('4. Balance sheet')
sp.row('inv_r', 'Investments / gross loans', '[BS.inv]/[Disbursement-AUM.gl]', [0.030, 0.030, 0.030], PCT)
sp.row('oa_r', 'Other assets excl. deferred tax / gross loans', '([BS.oa]-[BS.a_dta])/[Disbursement-AUM.gl]', [0.085, 0.085, 0.085], PCT)
sp.row('fa_r', 'Property, plant and right-of-use / gross loans', '[BS.a_ppe]/[Disbursement-AUM.gl]', [0.0035, 0.0032, 0.0030], PCT)
sp.row('ol_r', 'Other liabilities and provisions / gross loans', '[BS.ol]/[Disbursement-AUM.gl]', [0.063, 0.062, 0.061], PCT)

# ------------------------------------------------------------------ PL
pl.head('Rs crore')
pl.sec('1. Interest Income & Expense')
pl.row('il', 'Interest on loans', M(4721.26, 7671.97, 10231.71), '[Segment Profile.yld]*[Disbursement-AUM.avggl]')
same(pl, 'int', 'Total Interest Income', '[il]', bold=True)
yoy(pl, 'Interest Income Growth (%, YoY)', 'int')
pl.row('fc', 'Finance Costs', M(1244.25, 1937.13, 2882.76), f"[Segment Profile.cof]*{avg('BS.bor')}", bold=True)
yoy(pl, 'Finance Costs Growth (%, YoY)', 'fc')
same(pl, 'nii', 'Net Interest Income (NII = Interest Income - Finance Costs)', '[int]-[fc]', bold=True)
yoy(pl, 'NII Growth (%, YoY)', 'nii')
pl.gap()
pl.sec('2. Non-Interest & Other Income')
pl.row('fee', 'Fees & Commission Income', M(2268.60, 3124.01, 3935.90), '[Segment Profile.fee_r]*[Disbursement-AUM.avgaum]')
pl.row(None, '  of which: processing fees on co-lending', M(1067.40, 1435.34, 1833.93))
pl.row(None, '  of which: late payment fees and bounce charges', M(535.07, 703.73, 834.10))
pl.row(None, '  of which: servicing fees', M(467.98, 967.26, 1085.49))
pl.row('gp', 'Income from Guarantee Premium', M(572.24, 1040.77, 1463.33), '[Segment Profile.gp_r]*[Disbursement-AUM.avgoff]')
pl.row('ooi', 'Other Operating Income', M(156.53, 252.65, 214.54), '[Segment Profile.ooi_v]')
pl.row('oi', 'Other Income', M(82.26, 159.24, 169.21), '[Segment Profile.oi_v]')
same(pl, 'nonint', 'Total Non-Interest & Other Income', '[fee]+[gp]+[ooi]+[oi]', bold=True)
yoy(pl, 'Non-Interest & Other Income Growth (%, YoY)', 'nonint')
pl.gap()
same(pl, 'nti', 'Net Total Income (NTI = NII + Non-Interest Income)', '[nii]+[nonint]', bold=True)
yoy(pl, 'Net Total Income Growth (%, YoY)', 'nti')
same(pl, 'ti', 'Memo: Total Income', '[int]+[nonint]')
pl.gap()
pl.sec('3. Operating Expenses')
pl.row('emp', 'Employee Benefits Expense', M(824.96, 1105.10, 1477.35), '[Segment Profile.opx_r]*[Disbursement-AUM.avgaum]*[Segment Profile.emp_s]')
pl.row('dep', 'Depreciation and Amortisation', M(58.49, 68.21, 65.10), '[Segment Profile.dep_v]')
pl.row('oth', 'Other Expenses', M(1795.24, 2910.37, 3525.99), '[Segment Profile.opx_r]*[Disbursement-AUM.avgaum]*(1-[Segment Profile.emp_s])')
same(pl, 'opx', 'Total Operating Expenditure', '[emp]+[dep]+[oth]', bold=True)
yoy(pl, 'Operating Expenditure Growth (%, YoY)', 'opx')
same(pl, 'ci', 'Cost to Net Total Income (%)', '[opx]/[nti]', PCT)
same(pl, None, 'Opex / Average AUM (%)', '[opx]/[Disbursement-AUM.avgaum]', PCT)
pl.gap()
same(pl, 'ppop', 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', '[nti]-[opx]', bold=True)
yoy(pl, 'PPOP Growth (%, YoY)', 'ppop')
pl.gap()
pl.row('imp', 'Impairment on Financial Instruments (credit cost)', M(2521.77, 4662.32, 4200.00), '[imp_on]+[imp_off]', bold=True)
pl.row('imp_on', '  of which: on-book loans (ECL and write-offs)', M(1943.56, 2621.63, 2561.70), '[Asset Quality.cc_on]*[Disbursement-AUM.avggl]')
pl.row('imp_off', '  of which: co-lending guarantees and other', M(578.21, 2040.69, 1638.30), '[Asset Quality.cc_off]*[Disbursement-AUM.avgoff]')
yoy(pl, 'Impairment Growth (%, YoY)', 'imp')
same(pl, None, 'Credit Cost (%) = Impairment / Average AUM', '[imp]/[Disbursement-AUM.avgaum]', PCT)
pl.row('exc', 'Exceptional item (charge)', M(0, 0, 333.60), [0, 0, 0])
pl.gap()
same(pl, 'pbt', 'Profit Before Tax (PBT = PPOP - Impairment - Exceptional)', '[ppop]-[imp]-[exc]', bold=True)
yoy(pl, 'PBT Growth (%, YoY)', 'pbt')
pl.row('pbt_r', 'Memo: Profit Before Tax as reported', M(1356.18, 1565.51, 3529.89))
pl.row(None, 'CHECK: model PBT - reported (rounding only)', ['ROUND([pbt]-[pbt_r],0)'] * 3, None, RS)
pl.row('ctax', 'Current Tax (forecast: total tax charge)', M(420.81, 541.98, 1228.86), '[tax]')
pl.row('dtax', 'Deferred Tax charge / (credit)', M(-77.11, -113.79, -273.62), [0, 0, 0])
pl.row('tax', 'Total Tax Expense', ['[ctax]+[dtax]'] * 3, '[pbt]*[Segment Profile.tax_r]', bold=True)
same(pl, None, 'Effective Tax Rate (%)', '[tax]/[pbt]', PCT)
pl.gap()
same(pl, 'pat', 'Profit After Tax (PAT = PBT - Tax)', '[pbt]-[tax]', bold=True)
pl.row('pat_r', 'Memo: Profit After Tax as reported', M(1012.48, 1137.32, 2574.65))
pl.row(None, 'CHECK: model PAT - reported (rounding only)', ['ROUND([pat]-[pat_r],0)'] * 3, None, RS)
pl.row('patg', 'PAT Growth (%, YoY)', g('pat'), '[pat]/[pat~]-1', PCT)
pl.row('oci', 'Other Comprehensive Income (net of tax)', M(-7.54, -4.13, 0.49), [0, 0, 0])
same(pl, None, 'Total Comprehensive Income', '[pat]+[oci]', bold=True)
pl.gap()
pl.sec('4. Dividend and Per-Share Data')
pl.row('dps', 'Dividend Per Share (Rs, FV Rs 5)', [0, 0, 0], [0, 0, 0], RS)
same(pl, 'divt', 'Equity Dividend for the Year (Rs crore)', '[dps]*[shc]')
same(pl, None, 'Payout Ratio (% of PAT)', '[divt]/[pat]', PCT)
pl.row('shc', 'Period-end shares (crore)', [27.75, 30.96, 32.14], ['33.8012+[IPO Valuation.newsh@B]', '[shc~]', '[shc~]'], RS)
pl.row('shw', 'Weighted average shares (crore)', [27.75, 30.96, 31.99], ['33.8012+[IPO Valuation.newsh@B]*[IPO Valuation.wt@B]', '[shc]', '[shc]'], RS)
pl.row('eps', 'EPS (Rs) - reported diluted (A) / PAT / weighted shares (E)', [3.65, 3.67, 8.05], '[pat]/[shw]', RS, bold=True)
yoy(pl, 'EPS Growth (%, YoY)', 'eps')
pl.note('FY27E onwards: 33.80 crore fully diluted shares (incl. ESOP trust shares and converted preference shares) plus the fresh issue. FY26A uses the RHP net asset value share count.')


# ------------------------------------------------------------------ BS
def split(sh, key, label, hist, total):
    sh.row(key, label, hist, f'[{total}]*[{key}@D]/[{total}@D]')


bs.head('Rs crore')
bs.sec('Liabilities & Equity')
bs.row('sc', 'Equity Share Capital (FV Rs 5)', M(0.30, 0.31, 0.38), ['[PL.shc]*5', '[sc~]', '[sc~]'])
bs.row('ccps', 'Instruments entirely equity (preference shares; converted 22-Nov-2026)', M(26.58, 5494.14, 7637.69), [0, 0, 0])
bs.row('sprem', 'Securities Premium', M(9694.39, 9701.09, 9794.32), ['[sprem~]+[sc~]+[ccps~]+[call]+[ipo]-[sc]', '[sprem~]', '[sprem~]'])
bs.row('statr', 'Statutory Reserve (Sec 45-IC, RBI Act)', M(151.51, 351.89, 681.85), '[statr~]+0.2*[PL.pat]')
bs.row('esop', 'Share Based Payment Reserve', M(256.12, 324.59, 311.14), '[esop~]')
bs.row('re', 'Retained Earnings', M(254.74, 1187.55, 3432.73), '[re~]+0.8*[PL.pat]-[PL.divt]+[PL.oci]')
same(bs, 'oe', 'Reserves & Other Equity (incl. preference instruments)', '[ccps]+[sprem]+[statr]+[esop]+[re]', bold=True)
same(bs, 'nw', 'Net Worth', '[sc]+[oe]', bold=True)
bs.row('call', 'Memo: final call money on preference shares (received H1FY27)', [0, 0, 0], [107.25, 0, 0])
bs.row('ipo', 'Memo: IPO proceeds net of issue costs', [0, 0, 0], ['[IPO Valuation.fresh@B]-[IPO Valuation.cost@B]', 0, 0])
bs.gap()
rest = '([bor]*(1-[Segment Profile.mx_ncd]-[Segment Profile.mx_ptc]))'
bs.row('b_ncd', 'Debt Securities (non-convertible debentures)', M(5408.82, 7895.77, 16721.32), '[bor]*[Segment Profile.mx_ncd]')
bs.row('b_cp', 'Commercial Paper', M(488.95, 744.50, 249.64), [0, 0, 0])
bs.row('b_ptc', 'Pass-through Certificates (securitisation)', M(824.77, 1311.14, 2256.61), '[bor]*[Segment Profile.mx_ptc]')
bs.row('b_bank', 'Term Loans from Banks', M(2278.80, 2408.16, 8318.30), rest + '*[b_bank@D]/([b_bank@D]+[b_fi@D])')
bs.row('b_fi', 'Term Loans from Financial Institutions', M(4577.29, 5866.85, 7737.65), rest + '*[b_fi@D]/([b_bank@D]+[b_fi@D])')
bs.row('b_oth', 'Loans on demand and card dues', M(765.83, 501.05, 250.18), [0, 0, 0])
bs.row('bor', 'Total Borrowings', ['[b_ncd]+[b_cp]+[b_ptc]+[b_bank]+[b_fi]+[b_oth]'] * 3, '[Segment Profile.bor_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
split(bs, 'l_fin', 'Other Financial Liabilities (incl. lease liabilities)', M(900.55, 1118.74, 1879.06), 'ol')
split(bs, 'l_tp', 'Trade Payables', M(426.94, 617.89, 763.79), 'ol')
split(bs, 'l_tax', 'Current Tax Liabilities', M(87.57, 0, 23.79), 'ol')
split(bs, 'l_prov', 'Provisions', M(58.34, 87.91, 140.78), 'ol')
split(bs, 'l_non', 'Other Current Liabilities', M(56.20, 82.04, 608.19), 'ol')
bs.row('ol', 'Other Liabilities & Provisions', ['[l_fin]+[l_tp]+[l_tax]+[l_prov]+[l_non]'] * 3, '[Segment Profile.ol_r]*[Disbursement-AUM.gl]', bold=True)
same(bs, 'tle', 'Total Liabilities & Equity', '[nw]+[bor]+[ol]', bold=True)
bs.gap()
bs.sec('Assets')
same(bs, 'gl', 'Gross Loans (on-book)', '[Disbursement-AUM.gl]')
same(bs, 'less', 'Less: Impairment Loss Allowance (ECL)', '[Asset Quality.ecl]')
same(bs, 'loans', 'Loans (Net Advances, net of ECL)', '[gl]-[less]', bold=True)
bs.row('inv', 'Investments', M(134.01, 750.42, 113.51), '[Segment Profile.inv_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
bs.row('a_ppe', 'Property, Plant & Equipment (incl. right-of-use)', M(137.10, 139.45, 210.53), '[Segment Profile.fa_r]*[Disbursement-AUM.gl]')
bs.row('a_gw', 'Goodwill', M(12.09, 12.09, 12.09), '[a_gw~]')
bs.row('a_int', 'Other Intangible Assets', M(12.70, 4.36, 0.18), '[a_int~]')
same(bs, 'fa', 'Fixed Assets (incl. goodwill and intangibles)', '[a_ppe]+[a_gw]+[a_int]', bold=True)
bs.gap()


def split_oa(k, n, h):
    bs.row(k, n, h, f'([oa]-[a_dta])*[{k}@D]/([oa@D]-[a_dta@D])')


split_oa('a_rec', 'Trade Receivables', M(244.74, 180.73, 384.36))
split_oa('a_ofa', 'Other Financial Assets (mainly co-lending receivables)', M(2130.88, 2732.18, 3996.56))
split_oa('a_ctx', 'Income Tax Assets', M(49.07, 258.19, 82.44))
bs.row('a_dta', 'Deferred Tax Assets', M(439.57, 553.61, 827.06), [100, 115, 130])
split_oa('a_onf', 'Other Non-Financial Assets', M(95.83, 49.02, 79.68))
bs.row('oa', 'Other Assets', ['[a_rec]+[a_ofa]+[a_ctx]+[a_dta]+[a_onf]'] * 3, '[Segment Profile.oa_r]*[Disbursement-AUM.gl]+[a_dta]', bold=True)
bs.gap()
split(bs, 'a_cash', 'Cash and Cash Equivalents', M(992.74, 1854.06, 4352.64), 'cash')
split(bs, 'a_obb', 'Other Bank Balances', M(453.42, 630.89, 545.49), 'cash')
bs.row('cash', 'Cash & Bank Balances (forecast: balancing item)', ['[a_cash]+[a_obb]'] * 3, '[tle]-[loans]-[inv]-[fa]-[oa]', bold=True)
bs.gap()
same(bs, 'ta', 'Total Assets', '[loans]+[inv]+[fa]+[oa]+[cash]', bold=True)
same(bs, 'iea', 'Interest Earning Assets = Net Loans + Investments', '[loans]+[inv]')
bs.row('ta_r', 'Memo: reported Total Assets', M(26257.70, 37693.62, 60807.42))
bs.row('chk', 'CHECK: Total Assets - Total Liabilities & Equity (must = 0)', 'ROUND([ta]-[tle],2)', 'ROUND([ta]-[tle],2)', RS)
bs.row(None, 'CHECK: model Total Assets - reported (rounding only)', ['ROUND([ta]-[ta_r],0)'] * 3, None, RS)
same(bs, None, 'Liquid assets (cash + investments) / Total Assets', '([cash]+[inv])/[ta]', PCT)
bs.gap()
bs.sec('Per-Share Data')
same(bs, 'shm', 'Period-end shares (crore)', '[PL.shc]', RS)
same(bs, 'bvps', 'Book Value per Share (Rs)', '[nw]/[shm]', RS)
same(bs, 'ns3', 'Net Stage 3 Loans', '[Asset Quality.s3]-[Asset Quality.p3]')
same(bs, 'abvps', 'Adjusted Book Value per Share (Rs, net of net Stage 3)', '([nw]-[ns3])/[shm]', RS)
bs.gap()
bs.sec('Borrowing Mix (% of total borrowings)')
for n, k in [('NCD', 'b_ncd'), ('Bank term loans', 'b_bank'), ('Financial institution term loans', 'b_fi'), ('Securitisation', 'b_ptc'), ('Commercial paper', 'b_cp')]:
    same(bs, None, n, f'[{k}]/[bor]', PCT)

# ------------------------------------------------------------------ Asset quality
aq.head('Rs crore')
aq.sec('1. On-book loans')
aq.row('g3r', 'Gross Stage 3 (GNPA) %', '[s3]/[Disbursement-AUM.gl]', [0.0165, 0.0170, 0.0175], PCT)
aq.row('g2r', 'Stage 2 %', '[s2]/[Disbursement-AUM.gl]', [0.0165, 0.0165, 0.0165], PCT)
aq.row('s1', 'Stage 1 gross loans', M(21823.01, 30594.07, 51137.21), '[Disbursement-AUM.gl]-[s2]-[s3]')
aq.row('s2', 'Stage 2 gross loans', M(602.42, 611.95, 643.50), '[Disbursement-AUM.gl]*[g2r]')
aq.row('s3', 'Stage 3 gross loans', M(446.18, 931.74, 631.32), '[Disbursement-AUM.gl]*[g3r]')
aq.row('c1', 'Stage 1 ECL coverage', '[p1]/[s1]', [0.0255, 0.0255, 0.0255], PCT)
aq.row('c2', 'Stage 2 ECL coverage', '[p2]/[s2]', [0.485, 0.485, 0.485], PCT)
aq.row('c3', 'Stage 3 provision coverage (PCR)', '[p3]/[s3]', [0.765, 0.750, 0.750], PCT)
aq.row('p1', 'ECL - Stage 1', M(720.14, 699.31, 1397.20), '[s1]*[c1]')
aq.row('p2', 'ECL - Stage 2', M(289.71, 267.09, 315.82), '[s2]*[c2]')
aq.row('p3', 'ECL - Stage 3', M(306.21, 642.74, 496.13), '[s3]*[c3]')
same(aq, 'ecl', 'Total ECL', '[p1]+[p2]+[p3]', bold=True)
same(aq, 'nnpa', 'Net Stage 3 (NNPA) %', '([s3]-[p3])/([Disbursement-AUM.gl]-[p3])', PCT)
aq.gap()
aq.sec('2. Credit cost')
aq.row('cc_on', 'On-book credit cost / average on-book loans', [None, '[PL.imp_on]/[Disbursement-AUM.avggl]', '[PL.imp_on]/[Disbursement-AUM.avggl]'], [0.0550, 0.0560, 0.0560], PCT)
aq.row('cc_off', 'Guarantee cost / average off-book AUM', [None, '[PL.imp_off]/[Disbursement-AUM.avgoff]', '[PL.imp_off]/[Disbursement-AUM.avgoff]'], [0.0520, 0.0540, 0.0540], PCT)
same(aq, 'cc', 'Total credit cost / average AUM', '[PL.imp]/[Disbursement-AUM.avgaum]', PCT, bold=True)
aq.row('wo', 'Implied net on-book write-off (charge less ECL build)', [None, '[PL.imp_on]-([ecl]-[ecl~])', '[PL.imp_on]-([ecl]-[ecl~])'], '[PL.imp_on]-([ecl]-[ecl~])')
aq.note('H1FY27 annualised: on-book credit cost about 5.5%, guarantee cost about 5.1%, total 5.3% of AUM (FY25 10.0%, FY26 6.1%). Gross Stage 3 1.56%, PCR 78% at Sep-26. '
        'Loans over 180 days past due are written off, which holds reported Stage 3 low. FY28E-29E allow for seasoning after fast growth.', 40)

# ------------------------------------------------------------------ Capital
ca.head('Rs crore')
ca.row('inf', 'Capital infused from the fresh issue', [0, 0, 0], [400, 162.6, 0])
ca.row('t1', 'Tier I capital (forecast: opening + 95% of group PAT + infusion)', M(6964.75, 9339.83, 14112.35), '[t1~]+0.95*[PL.pat]+[inf]')
ca.row('t2', 'Tier II capital eligible (actuals capped at 1.25% of RWA)', ['0.0125*[rwa]'] * 3, '[rwa]*0.009')
ca.row('rwr', 'Risk weighted assets / consolidated total assets', '[rwa]/[BS.ta]', [1.00, 1.00, 1.00], PCT)
ca.row('rwa', 'Risk weighted assets', M(26818.49, 37661.56, 62493.81), '[BS.ta]*[rwr]')
same(ca, 'crar', 'CRAR %', '([t1]+[t2])/[rwa]', PCT, bold=True)
same(ca, None, 'Total assets / net worth (x), group', '[BS.ta]/[BS.nw]', X)
same(ca, None, 'Debt / equity (x), group', '[BS.bor]/[BS.nw]', X)
ca.note('Regulatory minimum CRAR 15% (Tier I 10%). Sep-26 actual 24.0% (Tier I 23.1%). The RHP CRAR caps Tier II at 1.25% of RWA; its total-capital row does not. The RHP plans Rs 400 cr into the subsidiary in FY27 and Rs 162.6 cr in FY28. No dividend assumed.')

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
    rt.row(key, label, [first, tmpl, tmpl], tmpl, fmt, bold)


PNL = [('r_int', 'Interest Income', '[PL.int]'), ('r_fc', 'Finance Costs', '[PL.fc]'), ('r_nii', 'Net Interest Income', '[PL.nii]'),
       ('r_oin', 'Non-Interest & Other Income', '[PL.nonint]'), ('r_nti', 'Net Total Income', '[PL.nti]'),
       ('r_opx', 'Total Operating Expenditure', '[PL.opx]'), ('r_ppop', 'Pre-Provisioning Operating Profit (PPOP)', '[PL.ppop]'),
       ('r_imp', 'Impairment (Net)', '[PL.imp]'), ('r_pbt', 'Profit Before Tax', '[PL.pbt]'), ('r_tax', 'Tax', '[PL.tax]'),
       ('r_pat', 'Profit After Tax (PAT)', '[PL.pat]')]
BAL = [('r_sc', 'Equity Capital', '[BS.sc]'), ('r_oe', 'Reserves & Other Equity', '[BS.oe]'), ('r_nw', 'Net Worth', '[BS.nw]'),
       ('r_bor', 'Total Borrowings', '[BS.bor]'), ('r_ol', 'Other Liabilities & Provisions', '[BS.ol]'),
       ('r_tle', 'Total Liabilities & Equity', '[BS.tle]'), ('r_loans', 'Advances (Net)', '[BS.loans]'), ('r_inv', 'Investments', '[BS.inv]'),
       ('r_fa', 'Fixed Assets', '[BS.fa]'), ('r_oa', 'Other Assets', '[BS.oa]'), ('r_cash', 'Cash & Bank Balances', '[BS.cash]'),
       ('r_ta', 'Total Assets', '[BS.ta]'), ('r_aum', 'Memo: AUM', '[Disbursement-AUM.aum]'),
       ('r_dis', 'Memo: Disbursements', '[Disbursement-AUM.dis]')]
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
prior('r_ya', 'Yield on Advances (% , loan interest / average net advances)', f"[PL.il]/{avg('BS.loans')}")
prior('r_cof', 'Cost of Funds (%, finance cost / average borrowings)', f"[PL.fc]/{avg('BS.bor')}")
prior(None, 'Spread (%) = Yield on Advances - Cost of Funds', '[r_ya]-[r_cof]')
prior('r_nim', 'NIM (%) = NII / average Interest Earning Assets', f"[PL.nii]/{avg('BS.iea')}")
prior(None, 'NTI / average Total Assets (%)', f"[PL.nti]/{avg('BS.ta')}")
for n, f in [('Company basis: Net total income / average AUM (%)', '[PL.nti]/[Disbursement-AUM.avgaum]'),
             ('Company basis: NII / average AUM (%)', '[PL.nii]/[Disbursement-AUM.avgaum]'),
             ('Company basis: RoA on average AUM, before exceptional (%)', '([PL.pat]+[PL.exc])/[Disbursement-AUM.avgaum]')]:
    rt.row(None, n, f, f, PCT)
rt.gap()
rt.sec('Other Operating Indicators')
for n, f, fm in [('Cost to Net Total Income (%)', '[PL.ci]', PCT), ('Opex / average AUM (%)', '[PL.opx]/[Disbursement-AUM.avgaum]', PCT),
                 ('Interest Income / Total Income (%)', '[PL.int]/[PL.ti]', PCT), ('Non-Interest Income / Net Total Income (%)', '[PL.nonint]/[PL.nti]', PCT),
                 ('Debt-Equity Ratio (x)', '[r_bor]/[r_nw]', X), ('Leverage (x) = Total Assets / Net Worth', '[r_ta]/[r_nw]', X)]:
    rt.row(None, n, f, f, fm)
rt.gap()
rt.sec('Capital Adequacy')
for n, f, fm in [('CRAR (%)', '[Capital Adequacy.crar]', PCT), ('Tier I (%)', '[Capital Adequacy.t1]/[Capital Adequacy.rwa]', PCT),
                 ('RWA / Total Assets (x)', '[Capital Adequacy.rwr]', X)]:
    rt.row(None, n, f, f, fm)
rt.gap()
rt.sec('Valuation Table')
rt.row(None, 'Net Profit (Rs Mn)', '[r_pat]', '[r_pat]', NUM)
rt.row(None, 'Shares in Issue (Mn, FV Rs 5)', '[PL.shc]*10', '[PL.shc]*10', NUM)
rt.row('r_eps', 'EPS (Rs)', '[PL.eps]', '[PL.eps]', RS)
prior(None, 'EPS Growth (%)', '[r_eps]/[r_eps~]-1')
rt.row('r_pe', 'P/E (x)', '$B$2/[r_eps]', '$B$2/[r_eps]', X)
rt.row('r_bv', 'Book Value per Share (Rs)', '[BS.bvps]', '[BS.bvps]', RS)
rt.row('r_pb', 'P/BV (x)', '$B$2/[r_bv]', '$B$2/[r_bv]', X)
rt.row('r_abv', 'Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', '[BS.abvps]', '[BS.abvps]', RS)
rt.row('r_pabv', 'P/ABV (x)', '$B$2/[r_abv]', '$B$2/[r_abv]', X)
prior('r_roaa', 'ROAA (%) = PAT / average Total Assets', f"[PL.pat]/{avg('BS.ta')}")
prior('r_roae', 'ROAE (%) = PAT / average Net Worth', f"[PL.pat]/{avg('BS.nw')}", first=0.1028)
rt.row('r_dps', 'Dividend Per Share (Rs)', '[PL.dps]', '[PL.dps]', RS)
rt.row(None, 'Dividend Yield (%)', '[r_dps]/$B$2', '[r_dps]/$B$2', PCT)
rt.row(None, 'Market cap at price in B2 (Rs crore, post-issue shares)', '$B$2*[PL.shc@G]', '$B$2*[PL.shc@G]', NUM)
rt.note('Multiples use the price in B2. FY24A-26A use pre-issue book and shares; FY27E onwards include the IPO proceeds.')
rt.gap()
rt.sec('Du Pont Decomposition (% of average Total Assets)')
prior('d_int', 'Yield on Assets (Interest Income)', f"[PL.int]/{avg('BS.ta')}")
prior('d_fc', 'Less: Cost of Funds (Finance Costs)', f"[PL.fc]/{avg('BS.ta')}")
prior('d_nim', 'Net Interest Margin', '[d_int]-[d_fc]', bold=True)
prior('d_oth', 'Add: Non-Interest & Other Income', f"[PL.nonint]/{avg('BS.ta')}")
prior('d_opx', 'Less: Operating Expenses', f"[PL.opx]/{avg('BS.ta')}")
prior('d_imp', 'Less: Impairment / Credit Cost', f"[PL.imp]/{avg('BS.ta')}")
prior('d_exc', 'Less: Exceptional item', f"[PL.exc]/{avg('BS.ta')}")
prior('d_pbt', 'PBT Margin', '[d_nim]+[d_oth]-[d_opx]-[d_imp]-[d_exc]', bold=True)
prior('d_tax', 'Less: Tax', f"[PL.tax]/{avg('BS.ta')}")
prior('roa', 'ROAA', '[d_pbt]-[d_tax]', bold=True)
prior('lev', 'Leverage / Equity Multiplier (x)', f"{avg('BS.ta')}/{avg('BS.nw')}", X)
prior('roe', 'ROAE (%) = ROAA x Leverage', '[roa]*[lev]', first=0.1028, bold=True)
rt.note('FY24A RoE is the RHP figure (other FY24A averages need the FY23 balance sheet). The RHP FY26 RoE of 14.95% adds back the exceptional item; 13.23% is after it.')

# ------------------------------------------------------------------ IPO valuation
iv.head('Offer', ['Value'])


def one(key, label, val, fmt=NUM, bold=False):
    isf = isinstance(val, str) and '[' in val
    iv.row(key, label, [val], None, fmt, bold, cols=['B'])
    if not isf:
        iv.ws[f'B{iv.k[key]}'].fill = INFILL


one('floor', 'Floor price (Rs) - press reports', 170, RS)
one('cap', 'Cap price (Rs) - press reports', 179, RS)
one('price', 'Price assumed for share issue (Rs)', 179, RS)
one('fresh', 'Fresh issue (Rs crore)', 750)
one('cost', 'Issue costs borne by company (Rs crore, assumed 4% - not disclosed)', 30)
one('newsh', 'New shares (crore)', '[fresh]/[price]', RS)
one('wt', 'Fraction of FY27 the new shares are outstanding', 0.29, RS)
one('ofs', 'Offer for sale (Rs crore, at price)', '3.73404*[price]')
one('mcap', 'Post-issue market cap at price (Rs crore)', '[price]*[PL.shc@E]', bold=True)
iv.gap()
for label, px in [('Multiples at floor Rs 170', 'floor'), ('Multiples at cap Rs 179', 'cap')]:
    iv.head(label, ['FY26A', 'FY27E', 'FY28E', 'FY29E'])
    for n in ['P/E (post-issue market cap / PAT)', 'P/BV', 'P/ABV']:
        cells = []
        for src in ['D', 'E', 'F', 'G']:
            if n.startswith('P/E'):
                cells.append(f'[{px}@B]*[PL.shc@E]/[PL.pat@{src}]')
            elif src == 'D':
                base = '[BS.nw@D]+[fresh@B]-[cost@B]' if n == 'P/BV' else '[BS.nw@D]-[BS.ns3@D]+[fresh@B]-[cost@B]'
                cells.append(f'[{px}@B]*[PL.shc@E]/({base})')
            else:
                ref = 'bvps' if n == 'P/BV' else 'abvps'
                cells.append(f'[{px}@B]/[BS.{ref}@{src}]')
        iv.row(None, n, cells, None, X, cols=['B', 'C', 'D', 'E'])
    iv.gap()
iv.note('FY26A P/BV and P/ABV are pro forma: March-2026 net worth plus the net fresh issue, on post-issue shares.')
iv.gap()
iv.head('Implied value per share on FY28E adjusted book', ['P/ABV (x)', 'Value (Rs)', 'vs cap price'])
for m in [1.25, 1.5, 1.75, 2.0, 2.25, 2.5]:
    r = iv.r
    iv.row(None, f'At {m:.2f}x', [m, '=B%d*%s' % (r, '[BS.abvps@F]'), '=C%d/%s-1' % (r, '[cap@B]')], None, X, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = RS
    iv.ws[f'D{r}'].number_format = PCT
iv.note('A sensitivity only; no target price or recommendation is set in this model.')
iv.gap()
iv.head('Sensitivity of FY28E PAT', ['PAT change (Rs cr)', '% of FY28E PAT', 'RoE change'])
for n, f in [('Loan yield +25 bp', '0.0025*[Disbursement-AUM.avggl@F]'), ('Cost of borrowings +25 bp', '-0.0025*AVERAGE([BS.bor@E],[BS.bor@F])'),
             ('Credit cost +50 bp of average AUM', '-0.005*[Disbursement-AUM.avgaum@F]'), ('Opex ratio +25 bp of average AUM', '-0.0025*[Disbursement-AUM.avgaum@F]')]:
    r = iv.r
    iv.row(None, n, ['=%s*(1-[Segment Profile.tax_r@F])' % f, '=B%d/[PL.pat@F]' % r, '=B%d/AVERAGE([BS.nw@E],[BS.nw@F])' % r], None, NUM, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = PCT
    iv.ws[f'D{r}'].number_format = PCT

# ------------------------------------------------------------------ Half-yearly
HC = ['B', 'C', 'D', 'E']
hy.head('Rs crore', ['H1FY26A', 'H2FY26A', 'H1FY27A', 'H2FY27E (implied)'])


def hrow(key, label, h1p, fyref, h1, h2f, fmt=NUM, bold=False):
    hy.row(key, label, [h1p, fyref, h1, h2f], None, fmt, bold, cols=HC)


for k, n, h1p, h1, src in [('il', 'Interest on loans', 439.587, 696.374, '[PL.il@{y}]'),
                           ('oin', 'Fees, guarantee premium and other income', 265.821, 419.962, '([PL.ti@{y}]-[PL.il@{y}])'),
                           ('fc', 'Finance costs', 121.355, 216.775, '[PL.fc@{y}]'),
                           ('opx', 'Operating expenses', 218.134, 340.781, '[PL.opx@{y}]'),
                           ('imp', 'Impairment', 200.917, 258.136, '[PL.imp@{y}]'),
                           ('exc', 'Exceptional item', 0, 0, '[PL.exc@{y}]'),
                           ('tax', 'Tax', 39.168, 76.055, '[PL.tax@{y}]')]:
    hrow(k, n, h1p, '%s-[%s@B]' % (src.format(y='D'), k), h1, '%s-[%s@D]' % (src.format(y='E'), k))
hy.row('ppop', 'PPOP', ['[il]+[oin]-[fc]-[opx]'] * 4, None, NUM, True, cols=HC)
hy.row('pat', 'Profit after tax', ['[ppop]-[imp]-[exc]-[tax]'] * 4, None, NUM, True, cols=HC)
hy.gap()
hrow('dis', 'Disbursements', 6905.727, '[Disbursement-AUM.dis@D]-[dis@B]', 10722.621, '[Disbursement-AUM.dis@E]-[dis@D]')
hrow('aum', 'AUM (closing)', 6435.127, '[Disbursement-AUM.aum@D]', 10853.908, '[Disbursement-AUM.aum@E]')
hrow('avg', 'Average AUM (half-year)', '([Disbursement-AUM.aum@C]+[aum])/2', '([aum~]+[aum])/2', '([aum~]+[aum])/2', '([aum~]+[aum])/2')
for n, f in [('Loan interest / average AUM (annualised)', '2*[il]/[avg]'), ('Opex / average AUM (annualised)', '2*[opx]/[avg]'),
             ('Credit cost (annualised)', '2*[imp]/[avg]'), ('PAT / average AUM (annualised)', '2*[pat]/[avg]')]:
    hy.row(None, n, [f] * 4, None, PCT, cols=HC)
hy.row(None, 'PAT growth over same half of prior year', [None, None, '[pat]/[pat@B]-1', '[pat]/[pat@C]-1'], None, PCT, cols=HC)
hy.note('H2FY27E is the FY27E forecast less the H1FY27 actual; use it to judge whether the full-year forecast is realistic. H2FY26A carries the Rs 33 cr exceptional charge.')

# ------------------------------------------------------------------ Executive summary
es.ws.merge_cells('A2:G2')
es.ws['A2'] = 'Built from the RHP dated 4-Dec-2026. FY24A-FY26A are restated actuals; FY27E-FY29E are our estimates. The company gives no guidance in the offer documents.'
es.ws['A2'].font = font(italic=True, color='595959')
es.r = 4
es.sec('1. Snapshot')
for a, b in [('Business', 'Digital consumer lender (Fibe): personal loans and checkout finance, through the NBFC subsidiary EarlySalary Services and 10 co-lenders'),
             ('Franchise', '16.1 lakh active customers, 12,749 merchant touchpoints, 1,362 employees (Sep-26)'),
             ('AUM', 'Rs 10,854 cr at Sep-26, +69% YoY; 43% co-lent off the balance sheet; personal loans 76%'),
             ('Asset quality', 'Gross Stage 3 1.56%, net 0.34%, PCR 78% (Sep-26); 97.8% of on-book loans unsecured'),
             ('Capital / rating', 'Subsidiary CRAR 24.0%; CRISIL A Stable, CARE A Stable'),
             ('Ownership', 'No identifiable promoter; TPG Rise Fund, Norwest, Eight Roads, Piramal Finance and others'),
             ('Offer', 'Rs 170-179; fresh Rs 750 cr + sale of 3.73 cr shares; 10-14 Dec 2026')]:
    es.ws.cell(es.r, 1, a).font = font(bold=True)
    es.ws.merge_cells(start_row=es.r, start_column=2, end_row=es.r, end_column=7)
    c = es.ws.cell(es.r, 2, b)
    c.font = font()
    c.alignment = Alignment(wrap_text=True, vertical='top')
    es.r += 1
es.gap()
es.head('2. Output summary (live-linked, Rs crore)')
for n, src, fmt in [('AUM', 'Disbursement-AUM.aum', NUM), ('AUM growth', 'Disbursement-AUM.aumg', PCT), ('Disbursements', 'Disbursement-AUM.dis', NUM),
                    ('Net interest income', 'PL.nii', NUM), ('Non-interest income', 'PL.nonint', NUM), ('PPOP', 'PL.ppop', NUM), ('Profit after tax', 'PL.pat', NUM), ('Net worth', 'BS.nw', NUM),
                    ('NIM (on average interest earning assets)', 'Ratios.r_nim', PCT), ('Credit cost (on average AUM)', 'Asset Quality.cc', PCT), ('RoA', 'Ratios.roa', PCT), ('RoE', 'Ratios.roe', PCT),
                    ('Gross Stage 3', 'Asset Quality.g3r', PCT), ('CRAR (subsidiary)', 'Capital Adequacy.crar', PCT), ('EPS (Rs)', 'PL.eps', RS), ('BVPS (Rs)', 'BS.bvps', RS),
                    ('P/E at issue price (x)', 'Ratios.r_pe', X), ('P/BV at issue price (x)', 'Ratios.r_pb', X)]:
    es.row(None, n, f'[{src}]', f'[{src}]', fmt)
es.row(None, 'CHECK: balance sheet difference', '[BS.chk]', '[BS.chk]', RS)
es.note('Yellow cells on the driver tabs are forecast inputs. FY24A-26A multiples use pre-issue figures.')

resolve()
for ws in wb.worksheets:
    ws.freeze_panes = 'B4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved', OUT)
