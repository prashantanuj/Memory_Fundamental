"""Builds the Moneyview model (house 9-tab NBFC pattern + IPO Valuation). Rerun regenerates the file.
Actuals: the data workbook in ..\\02 Data Collection (RHP 20-Sep-2026). Rs crore; Ratios tab in Rs million."""
import os
import re
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'Moneyview - Financial Model.xlsx')

CMP = 34.0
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


# ------------------------------------------------------------------ data (from the data workbook)
data = load_workbook(os.path.join(HERE, '..', '02 Data Collection', 'Moneyview - IPO Data Collection.xlsx'), data_only=True)


def row5(tab, label):
    """FY24, FY25, FY26, Q1FY26, Q1FY27 for a row of the data workbook."""
    for r in data[tab].iter_rows(min_col=1, max_col=6, values_only=True):
        if r[0] == label:
            return [v or 0 for v in r[1:6]]
    raise KeyError((tab, label))


def D(tab, label):
    return row5(tab, label)[:3]


def plus(*lists):
    return [sum(v) for v in zip(*lists)]


es = S('Executive Summary', 'MONEYVIEW LTD - IPO FINANCIAL MODEL - EXECUTIVE SUMMARY', (62, 14, 14, 14, 14, 14, 14))
rt = S('Ratios', 'MONEYVIEW - RATIO ANALYSIS')
sp = S('Segment Profile', 'YIELD, FEE, FUNDING AND COST DRIVERS')
pl = S('PL', 'PROFIT AND LOSS (Rs crore)')
bs = S('BS', 'BALANCE SHEET (Rs crore)')
da = S('Disbursement-AUM', 'DISBURSEMENT-LED AUM BUILD (Rs crore)')
qt = S('Quarterly', 'QUARTERLY VIEW (Rs crore) - the RHP gives the June quarters only')
aq = S('Asset Quality', 'ASSET QUALITY (Rs crore) - on-book loans and default loss guarantees')
ca = S('Capital Adequacy', 'CAPITAL ADEQUACY (Rs crore) - Whizdm Finance (lending subsidiary)')
iv = S('IPO Valuation', 'IPO TERMS AND VALUATION')

# ------------------------------------------------------------------ Disbursement-AUM
da.head('Rs crore')
da.sec('1. Disbursements (FY27E-29E: input)')
da.row('dis', 'Loan disbursals (personal loans, own book and partners)', D('Loan Book', 'Loan disbursals'), [30000, 37500, 45000], bold=True)
yoy(da, 'Disbursement growth', 'dis')
da.gap()
da.sec('2. Managed AUM roll-forward: (opening + disbursement) less repayments and write-offs')
t = '1-[aum]/([aum~]+[dis])'
da.row('ro', 'Repaid / written off, % of (opening + disbursed)', [None, t, t], [0.465, 0.465, 0.465], PCT)
da.row('aum', 'Managed AUM (closing)', D('Loan Book', 'Managed AUM'), '([aum~]+[dis])*(1-[ro])', bold=True)
da.row('aumg', 'AUM growth', g('aum'), '[aum]/[aum~]-1', PCT)
da.row('avgaum', 'Average managed AUM (opening-closing)', [10272.4, avg('aum'), avg('aum')], avg('aum'))
da.gap()
da.sec('3. On-book and partner split')
da.row('onb', 'On-book share of managed AUM', ['[gl]/[aum]'] * 3, [0.26, 0.27, 0.27], PCT)
da.row('gl', 'Gross on-book loans', D('Loan Book', 'On-book (gross loans of WFPL)'), '[aum]*[onb]', bold=True)
da.row('off', 'Off-book (partner lender) AUM', ['[aum]-[gl]'] * 3, '[aum]-[gl]', bold=True)
da.row('avggl', 'Average on-book loans', [1204.15, avg('gl'), avg('gl')], avg('gl'))
da.row('avgoff', 'Average off-book AUM', [None, avg('off'), avg('off')], avg('off'))
da.gap()
da.sec('4. Franchise')
da.row('reg', 'Registered users (million)', D('Operations', 'Registered users (million)'), [158, 180, 200])
da.row('mon', 'Monetised users (million)', D('Operations', 'Monetised users (million)'), [14.5, 18.0, 21.5])
da.row('emp_n', 'Employees', D('Operations', 'Employees'), [850, 975, 1100], INT)
da.note('FY24A average AUM is derived from the RHP impairment ratio; FY24A average on-book loans use the Mar-23 gross loans of Rs 371 cr. '
        'Q1FY27: disbursals Rs 7,152 cr (+40% YoY), AUM Rs 22,520 cr (+27% YoY). FY27E AUM growth of about 29% eases to 26% and 23%.', 40)

# ------------------------------------------------------------------ Segment Profile
sp.head('Drivers')
sp.sec('1. Income drivers')
sp.row('yld', 'Yield: portfolio interest / average on-book loans', ['[PL.il]/[Disbursement-AUM.avggl]'] * 3, [0.272, 0.268, 0.265], PCT, bold=True)
sp.row('fee_r', 'Fees and commission / average managed AUM', ['[PL.fee]/[Disbursement-AUM.avgaum]'] * 3, [0.107, 0.103, 0.100], PCT)
sp.row('gain_v', 'Gain on derecognition, direct assignment (Rs crore)', '[PL.gain]', [75, 90, 105])
sp.row('ooi_v', 'Interest on lien deposits (Rs crore)', '[PL.ooi]', [46, 54, 62])
sp.row('oi_v', 'Other income (Rs crore)', '[PL.oi]', [95, 110, 120])
sp.note('Q1FY27 annualised: loan yield 27.6%, fees 11.5% of average AUM. Fees are assumed to ease as partner lending matures and ticket size rises.')
sp.gap()
sp.sec('2. Borrowing and cost')
sp.row('bor_r', 'Borrowings / gross on-book loans', '[BS.bor]/[Disbursement-AUM.gl]', [0.86, 0.87, 0.88], PCT)
for key, lab, v in [('mx_ncd', 'NCD share of borrowings', 0.62), ('mx_cp', 'Commercial paper share', 0.03), ('mx_ptc', 'Securitisation share', 0.12)]:
    src = {'mx_ncd': 'b_ncd', 'mx_cp': 'b_cp', 'mx_ptc': 'b_ptc'}[key]
    sp.row(key, lab, '[BS.%s]/[BS.bor]' % src, [v, v, v], PCT)
sp.row('cof', 'Cost of borrowings (finance cost / average borrowings)', [None, f"[PL.fc]/{avg('BS.bor')}", f"[PL.fc]/{avg('BS.bor')}"], [0.139, 0.136, 0.134], PCT, bold=True)
sp.row(None, 'Spread: loan yield less cost of borrowings', [None, '[yld]-[cof]', '[yld]-[cof]'], '[yld]-[cof]', PCT)
sp.note('Cost of borrowings was 14.7% in FY26 and 14.1% annualised in Q1FY27 as disclosed; the rating moved up to A- in August 2025.')
sp.gap()
sp.sec('3. Operating cost and tax')
sp.row('opx_r', 'Employee + other expense / average managed AUM', '([PL.emp]+[PL.oth])/[Disbursement-AUM.avgaum]', [0.066, 0.0635, 0.0615], PCT)
sp.row('emp_s', 'Employee share of those two', '[PL.emp]/([PL.emp]+[PL.oth])', [0.235, 0.235, 0.235], PCT)
sp.row('dep_v', 'Depreciation and amortisation (Rs crore)', '[PL.dep]', [13, 16, 19])
sp.row('tax_r', 'Effective tax rate', '[PL.tax]/[PL.pbt]', [0.256, 0.256, 0.256], PCT)
sp.note('Operating cost ratio: 6.84% in FY25, 6.54% in FY26, about 6.9% annualised in Q1FY27. The offer documents give no guidance.')
sp.gap()
sp.sec('4. Balance sheet')
sp.row('inv_r', 'Investments / gross loans', '[BS.inv]/[Disbursement-AUM.gl]', [0.039, 0.035, 0.032], PCT)
sp.row('oa_r', 'Other assets excl. deferred tax / managed AUM (receivables, lien deposits)', '([BS.oa]-[BS.a_dta])/[Disbursement-AUM.aum]', [0.068, 0.067, 0.066], PCT)
sp.row('fa_r', 'Property, plant and right-of-use / gross loans', '[BS.a_ppe]/[Disbursement-AUM.gl]', [0.0070, 0.0065, 0.0060], PCT)
sp.row('ol_r', 'Other liabilities and provisions (incl. DLG provision) / managed AUM', '[BS.ol]/[Disbursement-AUM.aum]', [0.035, 0.035, 0.035], PCT)
sp.gap()
sp.sec('5. Lending subsidiary')
sp.row('wp', 'WFPL profit after tax (Rs crore)', D('Funding & Capital', 'Profit after tax'), [200, 260, 320])
sp.row('sbp', 'Share based payment credited to equity (Rs crore)', D('PL', 'Of staff cost: share based payments'), [60, 60, 60])

# ------------------------------------------------------------------ PL
pl.head('Rs crore')
pl.sec('1. Interest Income & Expense')
pl.row('il', 'Interest on loans', D('PL', 'Interest income on portfolio loans'), '[Segment Profile.yld]*[Disbursement-AUM.avggl]')
same(pl, 'int', 'Total Interest Income', '[il]', bold=True)
yoy(pl, 'Interest Income Growth (%, YoY)', 'int')
pl.row('fc', 'Finance Costs', D('PL', 'Finance costs'), f"[Segment Profile.cof]*{avg('BS.bor')}", bold=True)
yoy(pl, 'Finance Costs Growth (%, YoY)', 'fc')
same(pl, 'nii', 'Net Interest Income (NII = Interest Income - Finance Costs)', '[int]-[fc]', bold=True)
yoy(pl, 'NII Growth (%, YoY)', 'nii')
pl.gap()
pl.sec('2. Non-Interest & Other Income')
pl.row('fee', 'Fees & Commission Income', D('PL', 'Fees and commission income'), '[Segment Profile.fee_r]*[Disbursement-AUM.avgaum]')
pl.row('gain', 'Gain on Derecognition (direct assignment)', D('PL', 'Gain on derecognition (direct assignment)'), '[Segment Profile.gain_v]')
pl.row('ooi', 'Other Operating Income (interest on lien deposits)', D('PL', 'Other operating income (interest on lien deposits)'), '[Segment Profile.ooi_v]')
pl.row('oi', 'Other Income', D('PL', 'Other income'), '[Segment Profile.oi_v]')
same(pl, 'nonint', 'Total Non-Interest & Other Income', '[fee]+[gain]+[ooi]+[oi]', bold=True)
yoy(pl, 'Non-Interest & Other Income Growth (%, YoY)', 'nonint')
pl.gap()
same(pl, 'nti', 'Net Total Income (NTI = NII + Non-Interest Income)', '[nii]+[nonint]', bold=True)
yoy(pl, 'Net Total Income Growth (%, YoY)', 'nti')
same(pl, 'ti', 'Memo: Total Income', '[int]+[nonint]')
pl.gap()
pl.sec('3. Operating Expenses')
pl.row('emp', 'Employee Benefits Expense', D('PL', 'Employee benefits expense'), '[Segment Profile.opx_r]*[Disbursement-AUM.avgaum]*[Segment Profile.emp_s]')
pl.row('dep', 'Depreciation and Amortisation', D('PL', 'Depreciation and amortisation'), '[Segment Profile.dep_v]')
pl.row('oth', 'Other Expenses', D('PL', 'Other expenses'), '[Segment Profile.opx_r]*[Disbursement-AUM.avgaum]*(1-[Segment Profile.emp_s])')
same(pl, 'opx', 'Total Operating Expenditure', '[emp]+[dep]+[oth]', bold=True)
yoy(pl, 'Operating Expenditure Growth (%, YoY)', 'opx')
same(pl, 'ci', 'Cost to Net Total Income (%)', '[opx]/[nti]', PCT)
same(pl, None, 'Opex / Average AUM (%)', '[opx]/[Disbursement-AUM.avgaum]', PCT)
pl.gap()
same(pl, 'ppop', 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', '[nti]-[opx]', bold=True)
yoy(pl, 'PPOP Growth (%, YoY)', 'ppop')
pl.gap()
pl.row('imp', 'Impairment on Financial Instruments (credit cost)', D('PL', 'Impairment of financial instruments'), '[imp_on]+[imp_off]', bold=True)
pl.row('imp_on', '  of which: on-book loans (write-offs and ECL change)',
       plus(D('PL', 'Loans written off, net of recoveries'), D('PL', 'Change in ECL allowance on loans (balance)')), '[Asset Quality.cc_on]*[Disbursement-AUM.avggl]')
pl.row('imp_off', '  of which: default loss guarantees', D('PL', 'Default loss guarantee (DLG) expense'), '[Asset Quality.cc_off]*[Disbursement-AUM.avgoff]')
yoy(pl, 'Impairment Growth (%, YoY)', 'imp')
same(pl, None, 'Credit Cost (%) = Impairment / Average AUM', '[imp]/[Disbursement-AUM.avgaum]', PCT)
pl.row('exc', 'Exceptional items (charge)', D('PL', 'Exceptional items, (gain)/loss'), [0, 0, 0])
pl.gap()
same(pl, 'pbt', 'Profit Before Tax (PBT = PPOP - Impairment - Exceptional)', '[ppop]-[imp]-[exc]', bold=True)
yoy(pl, 'PBT Growth (%, YoY)', 'pbt')
pl.row('pbt_r', 'Memo: Profit Before Tax as reported', [198.303, 319.211, 327.354])
pl.row(None, 'CHECK: model PBT - reported (rounding only)', ['ROUND([pbt]-[pbt_r],0)'] * 3, None, RS)
pl.row('ctax', 'Current Tax (forecast: total tax charge)', D('PL', 'Current tax (incl. on exceptional items)'), '[tax]')
pl.row('dtax', 'Deferred Tax charge / (credit)', D('PL', 'Deferred tax'), [0, 0, 0])
pl.row('tax', 'Total Tax Expense', ['[ctax]+[dtax]'] * 3, '[pbt]*[Segment Profile.tax_r]', bold=True)
same(pl, None, 'Effective Tax Rate (%)', '[tax]/[pbt]', PCT)
pl.gap()
same(pl, 'pat', 'Profit After Tax (PAT = PBT - Tax)', '[pbt]-[tax]', bold=True)
pl.row('pat_r', 'Memo: Profit After Tax as reported', [171.147, 240.275, 242.705])
pl.row(None, 'CHECK: model PAT - reported (rounding only)', ['ROUND([pat]-[pat_r],0)'] * 3, None, RS)
pl.row('patg', 'PAT Growth (%, YoY)', g('pat'), '[pat]/[pat~]-1', PCT)
pl.row('patx', 'PAT before exceptional items', [171.147, 240.275, 397.344], '[pat]')
pl.row(None, 'PAT before exceptional items, growth', g('patx'), '[patx]/[patx~]-1', PCT)
pl.row('oci', 'Other Comprehensive Income (net of tax)', D('PL', 'Other comprehensive income'), [0, 0, 0])
same(pl, None, 'Total Comprehensive Income', '[pat]+[oci]', bold=True)
pl.gap()
pl.sec('4. Dividend and Per-Share Data')
pl.row('dps', 'Dividend Per Share (Rs, FV Re 1)', [0, 0, 0], [0, 0, 0], RS)
same(pl, 'divt', 'Equity Dividend for the Year (Rs crore)', '[dps]*[shc]')
same(pl, None, 'Payout Ratio (% of PAT)', '[divt]/[pat]', PCT)
pl.row('shc', 'Period-end shares, fully diluted (crore)', [143.82, 152.07, 152.74], ['153.9643+[IPO Valuation.newsh@B]', '[shc~]', '[shc~]'], RS)
pl.row('shw', 'Weighted average shares (crore)', [143.82, 152.07, 154.59], ['153.9643+[IPO Valuation.newsh@B]*[IPO Valuation.wt@B]', '[shc]', '[shc]'], RS)
pl.row('eps', 'EPS (Rs) - reported diluted (A) / PAT / weighted shares (E)', [1.19, 1.58, 1.57], '[pat]/[shw]', RS, bold=True)
yoy(pl, 'EPS Growth (%, YoY)', 'eps')
pl.note('FY24A-26A period-end shares are PAT / diluted EPS (FY26: net worth / NAV per share). FY27E onwards: 153.96 crore fully diluted pre-offer shares plus the fresh issue.')


# ------------------------------------------------------------------ BS
def split(sh, key, label, hist, total):
    sh.row(key, label, hist, f'[{total}]*[{key}@D]/[{total}@D]')


bs.head('Rs crore')
bs.sec('Liabilities & Equity')
bs.row('sc', 'Equity Share Capital (FV Re 1)', D('BS', 'Equity share capital'), ['[sc~]+[ccps~]+[IPO Valuation.newsh@B]', '[sc~]', '[sc~]'])
bs.row('ccps', 'Instruments entirely equity (preference shares; assumed converted in FY27)', D('BS', 'Instruments entirely equity in nature (CCPS)'), [0, 0, 0])
bs.row('sprem', 'Securities Premium', [1408.993, 1449.192, 1452.685], ['[sprem~]+[ipo]-[IPO Valuation.newsh@B]', '[sprem~]', '[sprem~]'])
bs.row('statr', 'Statutory Reserve (Sec 45-IC, RBI Act)', [8.14, 24.412, 54.43], '[statr~]+0.2*[Segment Profile.wp]')
bs.row('drr', 'Debenture Redemption and Other Reserves', [0.007, 20.507, 26.511], '[drr~]')
bs.row('esop', 'Share Based Payment Reserve', [67.143, 94.604, 153.728], '[esop~]+[Segment Profile.sbp]')
bs.row('re', 'Retained Earnings', [84.931, 289.387, 497.708], '[re~]+[PL.pat]-0.2*[Segment Profile.wp]-[PL.divt]+[PL.oci]')
same(bs, 'oe', 'Reserves & Other Equity (incl. preference instruments)', '[ccps]+[sprem]+[statr]+[drr]+[esop]+[re]', bold=True)
same(bs, 'nw', 'Net Worth', '[sc]+[oe]', bold=True)
bs.row('ipo', 'Memo: IPO proceeds net of issue costs', [0, 0, 0], ['[IPO Valuation.fresh@B]-[IPO Valuation.cost@B]', 0, 0])
bs.gap()
FI = 'Funding & Capital'
bs.row('b_ncd', 'Debt Securities (non-convertible debentures)', D(FI, 'Non-convertible debentures'), '[bor]*[Segment Profile.mx_ncd]')
bs.row('b_cp', 'Commercial Paper', D(FI, 'Commercial paper'), '[bor]*[Segment Profile.mx_cp]')
bs.row('b_ptc', 'Securitisation Liabilities', D(FI, 'Securitisation liabilities'), '[bor]*[Segment Profile.mx_ptc]')
rest = '([bor]*(1-[Segment Profile.mx_ncd]-[Segment Profile.mx_cp]-[Segment Profile.mx_ptc]))'
bs.row('b_bank', 'Term Loans from Banks', D(FI, 'Term loans from banks'), rest + '*[b_bank@D]/([b_bank@D]+[b_fi@D])')
bs.row('b_fi', 'Term Loans from Financial Institutions', D(FI, 'Term loans from financial institutions'), rest + '*[b_fi@D]/([b_bank@D]+[b_fi@D])')
bs.row('b_eir', 'Effective Interest Rate Adjustment (within the above in forecasts)', D(FI, 'Effective interest rate adjustment'), [0, 0, 0])
bs.row('bor', 'Total Borrowings', ['[b_ncd]+[b_cp]+[b_ptc]+[b_bank]+[b_fi]+[b_eir]'] * 3, '[Segment Profile.bor_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
split(bs, 'l_fin', 'Other Financial Liabilities (incl. DLG provision and lease liabilities)',
      plus(D('BS', 'Other financial liabilities (incl. DLG provision)'), D('BS', 'Lease liabilities - non-current'), D('BS', 'Lease liabilities - current')), 'ol')
split(bs, 'l_tp', 'Trade Payables', D('BS', 'Trade payables'), 'ol')
split(bs, 'l_tax', 'Current Tax Liabilities', D('BS', 'Current tax liabilities'), 'ol')
split(bs, 'l_prov', 'Provisions', plus(D('BS', 'Provisions - non-current'), D('BS', 'Provisions - current')), 'ol')
split(bs, 'l_non', 'Other Current Liabilities', D('BS', 'Other current liabilities'), 'ol')
bs.row('ol', 'Other Liabilities & Provisions', ['[l_fin]+[l_tp]+[l_tax]+[l_prov]+[l_non]'] * 3, '[Segment Profile.ol_r]*[Disbursement-AUM.aum]', bold=True)
same(bs, 'tle', 'Total Liabilities & Equity', '[nw]+[bor]+[ol]', bold=True)
bs.gap()
bs.sec('Assets')
same(bs, 'gl', 'Gross Loans (on-book)', '[Disbursement-AUM.gl]')
same(bs, 'less', 'Less: Impairment Loss Allowance (ECL)', '[Asset Quality.ecl]')
same(bs, 'loans', 'Loans (Net Advances, net of ECL)', '[gl]-[less]', bold=True)
bs.row('inv', 'Investments', plus(D('BS', 'Investments - current'), D('BS', 'Investments - non-current (G-secs)')), '[Segment Profile.inv_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
bs.row('a_ppe', 'Property, Plant & Equipment (incl. right-of-use)', plus(D('BS', 'Property, plant and equipment'), D('BS', 'Right-of-use assets')), '[Segment Profile.fa_r]*[Disbursement-AUM.gl]')
bs.row('a_gw', 'Goodwill', D('BS', 'Goodwill'), '[a_gw~]')
bs.row('a_int', 'Other Intangible Assets', D('BS', 'Other intangible assets'), '[a_int~]')
same(bs, 'fa', 'Fixed Assets (incl. goodwill and intangibles)', '[a_ppe]+[a_gw]+[a_int]', bold=True)
bs.gap()


def split_oa(k, n, h):
    bs.row(k, n, h, f'([oa]-[a_dta])*[{k}@D]/([oa@D]-[a_dta@D])')


split_oa('a_rec', 'Trade Receivables', D('BS', 'Trade receivables'))
split_oa('a_ofa', 'Other Financial Assets (mainly lien deposits)',
         plus(D('BS', 'Other financial assets - non-current (mostly lien deposits)'), D('BS', 'Other financial assets - current (mostly lien deposits)')))
split_oa('a_ctx', 'Income Tax Assets', D('BS', 'Income tax assets (net)'))
bs.row('a_dta', 'Deferred Tax Assets', D('BS', 'Deferred tax assets (net)'), [50, 55, 60])
split_oa('a_onf', 'Other Non-Financial Assets', plus(D('BS', 'Other non-current assets'), D('BS', 'Other current assets')))
bs.row('oa', 'Other Assets', ['[a_rec]+[a_ofa]+[a_ctx]+[a_dta]+[a_onf]'] * 3, '[Segment Profile.oa_r]*[Disbursement-AUM.aum]+[a_dta]', bold=True)
bs.gap()
split(bs, 'a_cash', 'Cash and Cash Equivalents', D('BS', 'Cash and cash equivalents'), 'cash')
split(bs, 'a_obb', 'Other Bank Balances', D('BS', 'Other bank balances'), 'cash')
bs.row('cash', 'Cash & Bank Balances (forecast: balancing item)', ['[a_cash]+[a_obb]'] * 3, '[tle]-[loans]-[inv]-[fa]-[oa]', bold=True)
bs.gap()
same(bs, 'ta', 'Total Assets', '[loans]+[inv]+[fa]+[oa]+[cash]', bold=True)
same(bs, 'iea', 'Interest Earning Assets = Net Loans + Investments', '[loans]+[inv]')
bs.row('ta_r', 'Memo: reported Total Assets', [3519.501, 5632.42, 8104.854])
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
AQ = 'Asset Quality'
aq.head('Rs crore')
aq.sec('1. On-book loans')
aq.row('g3r', 'Gross Stage 3 (GNPA) %', '[s3]/[Disbursement-AUM.gl]', [0.0275, 0.0285, 0.0290], PCT)
aq.row('g2r', 'Stage 2 %', '[s2]/[Disbursement-AUM.gl]', [0.0300, 0.0300, 0.0300], PCT)
aq.row('s1', 'Stage 1 gross loans', D(AQ, 'Gross Stage 1'), '[Disbursement-AUM.gl]-[s2]-[s3]')
aq.row('s2', 'Stage 2 gross loans', D(AQ, 'Gross Stage 2'), '[Disbursement-AUM.gl]*[g2r]')
aq.row('s3', 'Stage 3 gross loans', D(AQ, 'Gross Stage 3'), '[Disbursement-AUM.gl]*[g3r]')
aq.row('c1', 'Stage 1 ECL coverage', '[p1]/[s1]', [0.0210, 0.0210, 0.0210], PCT)
aq.row('c2', 'Stage 2 ECL coverage', '[p2]/[s2]', [0.260, 0.260, 0.260], PCT)
aq.row('c3', 'Stage 3 provision coverage (PCR)', '[p3]/[s3]', [0.770, 0.770, 0.770], PCT)
aq.row('p1', 'ECL - Stage 1', D(AQ, 'Allowance - Stage 1'), '[s1]*[c1]')
aq.row('p2', 'ECL - Stage 2', D(AQ, 'Allowance - Stage 2'), '[s2]*[c2]')
aq.row('p3', 'ECL - Stage 3', D(AQ, 'Allowance - Stage 3'), '[s3]*[c3]')
same(aq, 'ecl', 'Total ECL', '[p1]+[p2]+[p3]', bold=True)
same(aq, 'nnpa', 'Net Stage 3 (NNPA) %', '([s3]-[p3])/([Disbursement-AUM.gl]-[p3])', PCT)
aq.gap()
aq.sec('2. Credit cost')
aq.row('cc_on', 'On-book credit cost / average on-book loans', ['[PL.imp_on]/[Disbursement-AUM.avggl]'] * 3, [0.112, 0.110, 0.110], PCT)
aq.row('cc_off', 'DLG expense / average off-book AUM', [None, '[PL.imp_off]/[Disbursement-AUM.avgoff]', '[PL.imp_off]/[Disbursement-AUM.avgoff]'], [0.0280, 0.0285, 0.0285], PCT)
same(aq, 'cc', 'Total credit cost / average managed AUM', '[PL.imp]/[Disbursement-AUM.avgaum]', PCT, bold=True)
aq.row('wo', 'Implied net on-book write-off (charge less ECL build)', [None, '[PL.imp_on]-([ecl]-[ecl~])', '[PL.imp_on]-([ecl]-[ecl~])'], '[PL.imp_on]-([ecl]-[ecl~])')
aq.row('al', 'Memo: platform-wide annualised losses on managed AUM (RHP)', D(AQ, 'Annualised losses (90+ DPD flow plus write-offs) on average managed AUM'), None, PCT)
aq.note('Q1FY27 annualised: on-book credit cost 11.4%, DLG expense 2.5% of average off-book AUM; Gross Stage 3 2.72%, PCR 79%. '
        'On-book loans are unsecured and written off early, so write-offs far exceed the Stage 3 stock.', 30)

# ------------------------------------------------------------------ Capital
ca.head('Rs crore')
ca.row('inf', 'Capital infused from the fresh issue', [0, 0, 0], [250, 0, 0])
ca.row('t1', 'Tier I capital (forecast: opening + WFPL profit + infusion)', D(FI, 'Tier I capital'), '[t1~]+[Segment Profile.wp]+[inf]')
ca.row('t2', 'Tier II capital', D(FI, 'Tier II capital'), [0, 0, 0])
ca.row('rwr', 'Risk weighted assets / consolidated gross on-book loans', '[rwa]/[Disbursement-AUM.gl]', [1.01, 1.01, 1.01], PCT)
ca.row('rwa', 'Risk weighted assets', D(FI, 'Risk weighted assets'), '[Disbursement-AUM.gl]*[rwr]')
same(ca, 'crar', 'CRAR %', '([t1]+[t2])/[rwa]', PCT, bold=True)
same(ca, None, 'Total assets / net worth (x), group', '[BS.ta]/[BS.nw]', X)
same(ca, None, 'Debt / equity (x), group', '[BS.bor]/[BS.nw]', X)
ca.note('Regulatory minimum CRAR 15% (Tier I 10%). Jun-26 actual 24.3%. The RHP plans Rs 250 cr into WFPL in FY27 and Rs 325 cr of DLG support over FY27-28. No dividend assumed.')

# ------------------------------------------------------------------ Ratios (Rs million)
rt.ws['A2'] = 'Price (Rs) - offer price 34; change here'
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
       ('r_ta', 'Total Assets', '[BS.ta]'), ('r_aum', 'Memo: Managed AUM', '[Disbursement-AUM.aum]'),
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
                 ('Stage-3 ECL Provision (Rs Mn)', '[Asset Quality.p3]*10', NUM), ('Credit Cost (% of average managed AUM)', '[Asset Quality.cc]', PCT),
                 ('On-book Credit Cost (% of average on-book loans)', '[Asset Quality.cc_on]', PCT)]:
    rt.row(None, n, f, f, fm)
rt.gap()
rt.sec('Yields / Costs / Margins')
prior('r_ya', 'Yield on Advances (% , loan interest / average net advances)', f"[PL.il]/{avg('BS.loans')}")
prior('r_cof', 'Cost of Funds (%, finance cost / average borrowings)', f"[PL.fc]/{avg('BS.bor')}")
prior(None, 'Spread (%) = Yield on Advances - Cost of Funds', '[r_ya]-[r_cof]')
prior('r_nim', 'NIM (%) = NII / average Interest Earning Assets', f"[PL.nii]/{avg('BS.iea')}")
prior(None, 'NTI / average Total Assets (%)', f"[PL.nti]/{avg('BS.ta')}")
for n, f in [('Platform basis: Net total income / average managed AUM (%)', '[PL.nti]/[Disbursement-AUM.avgaum]'),
             ('Platform basis: Fees / average managed AUM (%)', '[PL.fee]/[Disbursement-AUM.avgaum]'),
             ('Platform basis: PAT before exceptional / average managed AUM (%)', '[PL.patx]/[Disbursement-AUM.avgaum]')]:
    rt.row(None, n, f, f, PCT)
rt.gap()
rt.sec('Other Operating Indicators')
for n, f, fm in [('Cost to Net Total Income (%)', '[PL.ci]', PCT), ('Opex / average managed AUM (%)', '[PL.opx]/[Disbursement-AUM.avgaum]', PCT),
                 ('Interest Income / Total Income (%)', '[PL.int]/[PL.ti]', PCT), ('Non-Interest Income / Net Total Income (%)', '[PL.nonint]/[PL.nti]', PCT),
                 ('Debt-Equity Ratio (x)', '[r_bor]/[r_nw]', X), ('Leverage (x) = Total Assets / Net Worth', '[r_ta]/[r_nw]', X)]:
    rt.row(None, n, f, f, fm)
rt.gap()
rt.sec('Capital Adequacy (WFPL)')
for n, f, fm in [('CRAR (%)', '[Capital Adequacy.crar]', PCT), ('Tier I (%)', '[Capital Adequacy.t1]/[Capital Adequacy.rwa]', PCT),
                 ('RWA / Gross on-book loans (x)', '[Capital Adequacy.rwr]', X)]:
    rt.row(None, n, f, f, fm)
rt.gap()
rt.sec('Valuation Table')
rt.row(None, 'Net Profit (Rs Mn)', '[r_pat]', '[r_pat]', NUM)
rt.row(None, 'Shares in Issue (Mn, FV Re 1)', '[PL.shc]*10', '[PL.shc]*10', NUM)
rt.row('r_eps', 'EPS (Rs)', '[PL.eps]', '[PL.eps]', RS)
prior(None, 'EPS Growth (%)', '[r_eps]/[r_eps~]-1')
rt.row('r_pe', 'P/E (x)', '$B$2/[r_eps]', '$B$2/[r_eps]', X)
rt.row('r_bv', 'Book Value per Share (Rs)', '[BS.bvps]', '[BS.bvps]', RS)
rt.row('r_pb', 'P/BV (x)', '$B$2/[r_bv]', '$B$2/[r_bv]', X)
rt.row('r_abv', 'Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', '[BS.abvps]', '[BS.abvps]', RS)
rt.row('r_pabv', 'P/ABV (x)', '$B$2/[r_abv]', '$B$2/[r_abv]', X)
prior('r_roaa', 'ROAA (%) = PAT / average Total Assets', f"[PL.pat]/{avg('BS.ta')}")
prior('r_roae', 'ROAE (%) = PAT / average Net Worth', f"[PL.pat]/{avg('BS.nw')}", first=0.1065)
prior(None, 'ROAE before exceptional items (%)', f"[PL.patx]/{avg('BS.nw')}", first=0.1065)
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
prior('d_exc', 'Less: Exceptional items', f"[PL.exc]/{avg('BS.ta')}")
prior('d_pbt', 'PBT Margin', '[d_nim]+[d_oth]-[d_opx]-[d_imp]-[d_exc]', bold=True)
prior('d_tax', 'Less: Tax', f"[PL.tax]/{avg('BS.ta')}")
prior('roa', 'ROAA', '[d_pbt]-[d_tax]', bold=True)
prior('lev', 'Leverage / Equity Multiplier (x)', f"{avg('BS.ta')}/{avg('BS.nw')}", X)
prior('roe', 'ROAE (%) = ROAA x Leverage', '[roa]*[lev]', first=0.1065, bold=True)
rt.note('FY24A RoE is the RHP return on net worth (other FY24A averages need the FY23 balance sheet). FY26 RoE is 11.7% reported and 19.2% before exceptional items.')

# ------------------------------------------------------------------ IPO valuation
iv.head('Offer', ['Value'])


def one(key, label, val, fmt=NUM, bold=False):
    isf = isinstance(val, str) and '[' in val
    iv.row(key, label, [val], None, fmt, bold, cols=['B'])
    if not isf:
        iv.ws[f'B{iv.k[key]}'].fill = INFILL


one('floor', 'Floor price (Rs)', 32, RS)
one('cap', 'Cap price (Rs)', 34, RS)
one('price', 'Offer price - shares issued at (Rs)', 34, RS)
one('list', 'Listing price, 1-Oct-2026 (Rs) - web listings, unverified', 55, RS)
one('fresh', 'Fresh issue (Rs crore)', 750)
one('cost', 'Company share of offer expenses (Rs crore)', '90.964*[fresh]/([fresh]+[price]*10.04942)')
one('newsh', 'New shares (crore)', '[fresh]/[price]', RS)
one('wt', 'Fraction of FY27 the new shares are outstanding', 0.50, RS)
one('ofs', 'Offer for sale (Rs crore, at price)', '10.04942*[price]')
one('mcap', 'Post-issue market cap at offer price (Rs crore)', '[price]*[PL.shc@E]', bold=True)
iv.gap()
for label, px in [('Multiples at floor Rs 32', 'floor'), ('Multiples at offer price Rs 34', 'cap'), ('Multiples at listing price Rs 55 (unverified)', 'list')]:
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
iv.note('FY26A P/BV and P/ABV are pro forma: March-2026 net worth plus the net fresh issue, on post-issue shares. FY26A P/E uses reported PAT (after exceptional items).')
iv.gap()
iv.head('Implied value per share on FY28E adjusted book', ['P/ABV (x)', 'Value (Rs)', 'vs offer price'])
for m in [1.5, 2.0, 2.5, 3.0, 3.5]:
    r = iv.r
    iv.row(None, f'At {m:.2f}x', [m, '=B%d*%s' % (r, '[BS.abvps@F]'), '=C%d/%s-1' % (r, '[price@B]')], None, X, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = RS
    iv.ws[f'D{r}'].number_format = PCT
iv.note('A sensitivity only; no target price or recommendation is set in this model.')
iv.gap()
iv.head('Sensitivity of FY28E PAT', ['PAT change (Rs cr)', '% of FY28E PAT', 'RoE change'])
for n, f in [('Loan yield +25 bp', '0.0025*[Disbursement-AUM.avggl@F]'), ('Cost of borrowings +25 bp', '-0.0025*AVERAGE([BS.bor@E],[BS.bor@F])'),
             ('Fee rate +25 bp of average AUM', '0.0025*[Disbursement-AUM.avgaum@F]'), ('On-book credit cost +50 bp', '-0.005*[Disbursement-AUM.avggl@F]'),
             ('DLG expense +25 bp of off-book AUM', '-0.0025*[Disbursement-AUM.avgoff@F]'), ('Opex ratio +25 bp of average AUM', '-0.0025*[Disbursement-AUM.avgaum@F]')]:
    r = iv.r
    iv.row(None, n, ['=%s*(1-[Segment Profile.tax_r@F])' % f, '=B%d/[PL.pat@F]' % r, '=B%d/AVERAGE([BS.nw@E],[BS.nw@F])' % r], None, NUM, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = PCT
    iv.ws[f'D{r}'].number_format = PCT

# ------------------------------------------------------------------ Quarterly
HC = ['B', 'C', 'D', 'E']
qt.head('Rs crore', ['Q1FY26A', 'Q2-Q4FY26A', 'Q1FY27A', 'Q2-Q4FY27E (implied)'])


def qrow(key, label, q1p, fyref, q1, rest, fmt=NUM, bold=False):
    qt.row(key, label, [q1p, fyref, q1, rest], None, fmt, bold, cols=HC)


def q(tab, label):
    v = row5(tab, label)
    return [v[3], v[4]]


ooi_q = [plus(q('PL', 'Gain on derecognition (direct assignment)'), q('PL', 'Other operating income (interest on lien deposits)'), q('PL', 'Other income'))[i] for i in (0, 1)]
for k, n, vals, src in [('il', 'Interest on loans', q('PL', 'Interest income on portfolio loans'), '[PL.il@{y}]'),
                        ('fee', 'Fees and commission income', q('PL', 'Fees and commission income'), '[PL.fee@{y}]'),
                        ('oin', 'Gain on assignment, deposit interest and other income', ooi_q, '([PL.ti@{y}]-[PL.il@{y}]-[PL.fee@{y}])'),
                        ('fc', 'Finance costs', q('PL', 'Finance costs'), '[PL.fc@{y}]'),
                        ('opx', 'Operating expenses', plus(q('PL', 'Employee benefits expense'), q('PL', 'Depreciation and amortisation'), q('PL', 'Other expenses')), '[PL.opx@{y}]'),
                        ('imp', 'Impairment', q('PL', 'Impairment of financial instruments'), '[PL.imp@{y}]'),
                        ('exc', 'Exceptional items', q('PL', 'Exceptional items, (gain)/loss'), '[PL.exc@{y}]'),
                        ('tax', 'Tax', plus(q('PL', 'Current tax (incl. on exceptional items)'), q('PL', 'Deferred tax')), '[PL.tax@{y}]')]:
    qrow(k, n, vals[0], '%s-[%s@B]' % (src.format(y='D'), k), vals[1], '%s-[%s@D]' % (src.format(y='E'), k))
qt.row('ppop', 'PPOP', ['[il]+[fee]+[oin]-[fc]-[opx]'] * 4, None, NUM, True, cols=HC)
qt.row('pat', 'Profit after tax', ['[ppop]-[imp]-[exc]-[tax]'] * 4, None, NUM, True, cols=HC)
qt.row(None, 'Profit after tax, quarterly average', ['[pat]', '[pat]/3', '[pat]', '[pat]/3'], None, NUM, cols=HC)
qt.gap()
dis = q('Loan Book', 'Loan disbursals')
aum = q('Loan Book', 'Managed AUM')
qrow('dis', 'Disbursements', dis[0], '[Disbursement-AUM.dis@D]-[dis@B]', dis[1], '[Disbursement-AUM.dis@E]-[dis@D]')
qrow('aum', 'Managed AUM (closing)', aum[0], '[Disbursement-AUM.aum@D]', aum[1], '[Disbursement-AUM.aum@E]')
qrow('avg', 'Average AUM (period)', '([Disbursement-AUM.aum@C]+[aum])/2', '([aum~]+[aum])/2', '([aum~]+[aum])/2', '([aum~]+[aum])/2')
for n, f in [('Fees / average AUM (annualised)', '[fee]/[avg]'), ('Opex / average AUM (annualised)', '[opx]/[avg]'),
             ('Credit cost (annualised)', '[imp]/[avg]'), ('PAT / average AUM (annualised)', '[pat]/[avg]')]:
    qt.row(None, n, ['4*' + f, '4/3*' + f, '4*' + f, '4/3*' + f], None, PCT, cols=HC)
qt.row(None, 'PAT growth over same period of prior year', [None, None, '[pat]/[pat@B]-1', '[pat]/[pat@C]-1'], None, PCT, cols=HC)
qt.note('Q2-Q4FY27E is the FY27E forecast less the Q1FY27 actual; use it to judge whether the full-year forecast is realistic. Q2-Q4FY26A carries the Rs 207 cr exceptional charge.')

# ------------------------------------------------------------------ Executive summary
es.ws.merge_cells('A2:G2')
es.ws['A2'] = 'Built from the RHP dated 20-Sep-2026 and the prospectus dated 28-Sep-2026, as of the offer. FY24A-FY26A are restated actuals; FY27E-FY29E are our estimates. The company gives no guidance.'
es.ws['A2'].font = font(italic=True, color='595959')
es.r = 4
es.sec('1. Snapshot')
for a, b in [('Business', 'Digital personal-loan platform (lending service provider) with its own NBFC subsidiary, Whizdm Finance'),
             ('Franchise', '14.0 crore registered and 1.19 crore monetised users; 22 personal-loan partner lenders; no branches (Jun-26)'),
             ('AUM', 'Rs 22,520 cr managed at Jun-26, +27% YoY; 75% on partner books'),
             ('Asset quality', 'Own book: Gross Stage 3 2.72%, net 0.59%, PCR 79%; all unsecured'),
             ('Capital / rating', 'WFPL CRAR 24.3%; India Ratings A- (Positive)'),
             ('Ownership', 'Promoters and group 23.96% pre-offer; Accel, Tiger Global, Ribbit, Apis and others'),
             ('Offer', 'Rs 32-34; fresh Rs 750 cr + sale of 10.05 crore shares; 24-28 Sep 2026; listed 1-Oct-2026')]:
    es.ws.cell(es.r, 1, a).font = font(bold=True)
    es.ws.merge_cells(start_row=es.r, start_column=2, end_row=es.r, end_column=7)
    c = es.ws.cell(es.r, 2, b)
    c.font = font()
    c.alignment = Alignment(wrap_text=True, vertical='top')
    es.r += 1
es.gap()
es.head('2. Output summary (live-linked, Rs crore)')
for n, src, fmt in [('Managed AUM', 'Disbursement-AUM.aum', NUM), ('AUM growth', 'Disbursement-AUM.aumg', PCT), ('Disbursements', 'Disbursement-AUM.dis', NUM),
                    ('Net interest income', 'PL.nii', NUM), ('Non-interest income', 'PL.nonint', NUM), ('PPOP', 'PL.ppop', NUM), ('Profit after tax', 'PL.pat', NUM),
                    ('PAT before exceptional items', 'PL.patx', NUM), ('Net worth', 'BS.nw', NUM),
                    ('NIM (on average interest earning assets)', 'Ratios.r_nim', PCT), ('Credit cost (on average managed AUM)', 'Asset Quality.cc', PCT),
                    ('On-book credit cost', 'Asset Quality.cc_on', PCT), ('RoA', 'Ratios.roa', PCT), ('RoE', 'Ratios.roe', PCT),
                    ('Gross Stage 3', 'Asset Quality.g3r', PCT), ('CRAR (WFPL)', 'Capital Adequacy.crar', PCT), ('EPS (Rs)', 'PL.eps', RS), ('BVPS (Rs)', 'BS.bvps', RS),
                    ('P/E at price in Ratios!B2 (x)', 'Ratios.r_pe', X), ('P/BV at price in Ratios!B2 (x)', 'Ratios.r_pb', X)]:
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
