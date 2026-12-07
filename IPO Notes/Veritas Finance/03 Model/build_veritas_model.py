"""Builds the Veritas Finance model (house 9-tab NBFC pattern + IPO Valuation). Rerun regenerates the file.
Source of actuals: RHP dated 3-Dec-2026 (see ..\\02 Data Collection). Rs crore; Ratios tab in Rs million."""
import os
import re
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'Veritas Finance - Financial Model.xlsx')

CMP = 351.0
if os.path.exists(OUT):  # carry a manually changed price forward
    v = load_workbook(OUT, read_only=True)['Ratios']['B3'].value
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


# =====================================================================================
es = S('Executive Summary', 'VERITAS FINANCE LTD - IPO FINANCIAL MODEL - EXECUTIVE SUMMARY', (62, 14, 14, 14, 14, 14, 14))
rt = S('Ratios', 'VERITAS FINANCE - RATIO ANALYSIS')
sp = S('Segment Profile', 'YIELD, FUNDING AND COST DRIVERS')
pl = S('PL', 'PROFIT AND LOSS (Rs crore)')
bs = S('BS', 'BALANCE SHEET (Rs crore)')
da = S('Disbursement-AUM', 'DISBURSEMENT-LED AUM BUILD (Rs crore)')
hy = S('Half-Yearly', 'HALF-YEARLY VIEW (Rs crore) - the RHP gives half-years, not quarters')
aq = S('Asset Quality', 'ASSET QUALITY (Rs crore)')
ca = S('Capital Adequacy', 'CAPITAL ADEQUACY (Rs crore)')
iv = S('IPO Valuation', 'IPO TERMS AND VALUATION')

SEG = [('r', 'Rural business & home construction'), ('h', 'Affordable home'), ('v', 'Used commercial vehicle'), ('w', 'Unsecured working capital')]

# ------------------------------------------------------------------ Disbursement-AUM
da.head('Rs crore')
da.sec('1. Disbursements (FY27E-29E: growth input)')
dis_h = {'r': [2194.68, 2146.67, 2463.33], 'h': [750.07, 789.29, 847.73], 'v': [0.22, 350.58, 700.29], 'w': [757.46, 646.59, 568.19]}
dis_g = {'r': [0.24, 0.18, 0.17], 'h': [0.39, 0.25, 0.22], 'v': [0.385, 0.25, 0.20], 'w': [0.37, 0.15, 0.15]}
for k, n in SEG:
    da.row('g_' + k, f'{n} - disbursement growth', [None, f'[d_{k}]/[d_{k}~]-1', f'[d_{k}]/[d_{k}~]-1'] if k != 'v' else [None, None, '[d_v]/[d_v~]-1'], dis_g[k], PCT)
    da.row('d_' + k, f'{n} - disbursements', dis_h[k], f'[d_{k}~]*(1+[g_{k}])')
da.row('dis', 'Total disbursements', '[d_r]+[d_h]+[d_v]+[d_w]', '[d_r]+[d_h]+[d_v]+[d_w]', bold=True)
da.row(None, 'Total disbursement growth', [0.6494, '[dis]/[dis~]-1', '[dis]/[dis~]-1'], '[dis]/[dis~]-1', PCT)
da.gap()
da.sec('2. AUM roll-forward: opening + disbursement - repayments and write-offs')
aum_h = {'r': [4289.264, 5097.711, 5906.772], 'h': [824.297, 1408.631, 1952.491], 'v': [0.217, 325.488, 824.677], 'w': [610.009, 516.813, 450.353]}
runoff = {'r': [0.32, 0.32, 0.32], 'h': [0.21, 0.21, 0.21], 'v': [0.50, 0.50, 0.50], 'w': [1.10, 1.10, 1.10]}
for k, n in SEG:
    hist = [None, f'([a_{k}~]+[d_{k}]-[a_{k}])/[a_{k}~]', f'([a_{k}~]+[d_{k}]-[a_{k}])/[a_{k}~]'] if k != 'v' else [None, None, '([a_v~]+[d_v]-[a_v])/[a_v~]']
    da.row('ro_' + k, f'{n} - run-off, % of opening AUM', hist, runoff[k], PCT)
    da.row('a_' + k, f'{n} - closing AUM', aum_h[k], f'[a_{k}~]*(1-[ro_{k}])+[d_{k}]')
da.row('aum', 'Gross AUM (= gross on-book loans)', '[a_r]+[a_h]+[a_v]+[a_w]', '[a_r]+[a_h]+[a_v]+[a_w]', bold=True)
da.row('aumg', 'Gross AUM growth', [0.6198, '[aum]/[aum~]-1', '[aum]/[aum~]-1'], '[aum]/[aum~]-1', PCT)
da.row('avgaum', 'Average gross AUM (opening-closing)', [4535.129, avg('aum'), avg('aum')], avg('aum'))
da.note('FY24A average is the RHP quarterly average (FY23 segment balances are not in the RHP).')
da.gap()
da.sec('3. AUM mix')
for k, n in SEG:
    da.row('m_' + k, n, f'[a_{k}]/[aum]', f'[a_{k}]/[aum]', PCT)
da.gap()
da.sec('4. Franchise')
da.row('br', 'Branches', [382, 438, 444], '[br~]+[bradd]', INT)
da.row('bradd', 'Branch additions', [None, '[br]-[br~]', '[br]-[br~]'], [32, 35, 35], INT)
da.row('emp_n', 'Employees', [6299, 7796, 8329], '[emp_n~]*(1+[empg])', INT)
da.row('empg', 'Employee growth', [None, '[emp_n]/[emp_n~]-1', '[emp_n]/[emp_n~]-1'], [0.15, 0.13, 0.12], PCT)
da.row(None, 'AUM per branch', '[aum]/[br]', '[aum]/[br]')
da.note('Drivers: H1FY27 disbursements were Rs 2,933 cr (+60% YoY); FY27E +30% assumes H2 only modestly above H1. Run-off rates follow FY25A-H1FY27 experience. '
        'FY27E AUM growth of about 30% compares with 33.5% YoY at Sep-26; growth then moderates as the base rises. The industry report in the RHP projects secured MSME credit at 18-19% CAGR FY26-29.', 40)

# ------------------------------------------------------------------ Segment Profile (drivers)
sp.head('Drivers')
sp.sec('1. Portfolio yield build (drives interest on loans)')
dy = {'r': [0.2267, 0.2296, 0.2186, 0.2180, 0.2170, 0.2160], 'h': [0.1676, 0.1664, 0.1629, 0.1575, 0.1565, 0.1555],
      'v': [0.1884, 0.1906, 0.1856, 0.1830, 0.1820, 0.1810], 'w': [0.2704, 0.2729, 0.2735, 0.2660, 0.2640, 0.2620]}
for k, n in SEG:
    sp.row('y_' + k, f'{n} - yield (actuals: yield on disbursement)', dy[k][:3], dy[k][3:], PCT)
mix = '+'.join(f"[y_{k}]*(AVERAGE([Disbursement-AUM.a_{k}~],[Disbursement-AUM.a_{k}]))" for k, _ in SEG)
sp.row('ymix', 'Mix-weighted yield on disbursement basis', [None, f'({mix})/[Disbursement-AUM.avgaum]', f'({mix})/[Disbursement-AUM.avgaum]'], f'({mix})/[Disbursement-AUM.avgaum]', PCT)
sp.row('yprem', 'Portfolio premium over disbursement mix (actual = residual)', [None, '[yld]-[ymix]', '[yld]-[ymix]'], [0.0035, 0.0030, 0.0025], PCT)
sp.row('yld', 'Yield on average gross AUM', [0.2270, '[PL.il]/[Disbursement-AUM.avgaum]', '[PL.il]/[Disbursement-AUM.avgaum]'], '[ymix]+[yprem]', PCT, bold=True)
sp.note('H1FY27 yield on the same basis was 20.8% annualised, 36 bp above the disbursement-mix figure. The premium fades slowly. Segment yields ease only 10 bp a year after FY27E, so most of the decline comes from mix.')
sp.gap()
sp.sec('2. Treasury income')
sp.row('tr', 'Cash, bank balances and investments (closing)', '[BS.cash]+[BS.inv]', '[BS.cash]+[BS.inv]')
sp.row('try', 'Treasury yield (forecast: on opening balance, avoids circularity)', [None, '[PL.tri]/AVERAGE([tr~],[tr])', '[PL.tri]/AVERAGE([tr~],[tr])'], [0.057, 0.058, 0.058], PCT)
sp.gap()
sp.sec('3. Borrowing mix and cost (drives finance cost)')
sp.row('mx_ncd', 'NCD + CP share of borrowings', '[bncd]/[BS.bor]', [0.14, 0.15, 0.16], PCT)
sp.row('mx_sec', 'Securitisation share', '[bsec]/[BS.bor]', [0.11, 0.11, 0.11], PCT)
sp.row('bncd', 'NCD + commercial paper (closing)', [308.122, 568.309, 955.853], '[BS.bor]*[mx_ncd]')
sp.row('bsec', 'Securitisation (closing)', [507.194, 776.672, 809.851], '[BS.bor]*[mx_sec]')
sp.row('btl', 'Bank / FI term loans and others (closing)', [3180.491, 4284.261, 5608.393], '[BS.bor]-[bncd]-[bsec]')
sp.row('c_ncd', 'Cost - NCD + CP', [None, f"[PL.f_ncd]/{avg('bncd')}", f"[PL.f_ncd]/{avg('bncd')}"], [0.0860, 0.0865, 0.0865], PCT)
sp.row('c_sec', 'Cost - securitisation', [None, f"[PL.f_sec]/{avg('bsec')}", f"[PL.f_sec]/{avg('bsec')}"], [0.0885, 0.0895, 0.0895], PCT)
sp.row('c_tl', 'Cost - term loans', [None, f"[PL.f_tl]/{avg('btl')}", f"[PL.f_tl]/{avg('btl')}"], [0.0875, 0.0880, 0.0880], PCT)
sp.row('cof', 'Blended cost of borrowings (ex lease)', [0.0990, f"([PL.fc]-[PL.f_lease])/{avg('BS.bor')}", f"([PL.fc]-[PL.f_lease])/{avg('BS.bor')}"], f"([PL.fc]-[PL.f_lease])/{avg('BS.bor')}", PCT, bold=True)
sp.row(None, 'Spread: yield on AUM less cost of borrowings', '[yld]-[cof]', '[yld]-[cof]', PCT)
sp.note('H1FY27 annualised: NCD 8.2%, securitisation 8.5%, term loans 8.7%; incremental cost 8.66% (RHP). 73% of borrowings are floating rate. No further rate cut assumed.')
sp.gap()
sp.sec('4. Fee, cost and tax drivers')
sp.row('fee_r', 'Fee income / average AUM', '[PL.fee]/[Disbursement-AUM.avgaum]', [0.0047, 0.0047, 0.0047], PCT)
sp.row('dg_v', 'Direct-assignment gain (Rs crore)', '[PL.dg]', [15.0, 20.0, 22.0])
sp.row('fx_r', 'Fee expense / average AUM', '[PL.fx]/[Disbursement-AUM.avgaum]', [0.0004, 0.0004, 0.0004], PCT)
sp.row('opx_r', 'Operating expense (employee + D&A + other) / average AUM', '[PL.opx]/[Disbursement-AUM.avgaum]', [0.0768, 0.0745, 0.0722], PCT)
sp.row('emp_s', 'Employee share of operating expense', '[PL.emp]/[PL.opx]', [0.795, 0.795, 0.795], PCT)
sp.row('dep_s', 'D&A share of operating expense', '[PL.dep]/[PL.opx]', [0.043, 0.042, 0.041], PCT)
sp.row('tax_r', 'Effective tax rate', '[PL.tax]/[PL.pbt]', [0.2515, 0.2515, 0.2515], PCT)
sp.note('H1FY27 operating expense ran at 7.8% of average AUM. Gradual operating leverage assumed (about 20-25 bp a year); no guidance is available in the offer documents.')
sp.gap()
sp.sec('5. Balance sheet drivers')
sp.row('bor_r', 'Borrowings / gross AUM', '[BS.bor]/[Disbursement-AUM.aum]', [0.765, 0.785, 0.805], PCT)
sp.row('inv_r', 'Investments / gross AUM', '[BS.inv]/[Disbursement-AUM.aum]', [0.019, 0.019, 0.019], PCT)
sp.row('fa_r', 'Fixed assets and intangibles / gross AUM', '[BS.fa]/[Disbursement-AUM.aum]', [0.0045, 0.0043, 0.0041], PCT)
sp.row('oa_r', 'Other assets / gross AUM', '[BS.oa]/[Disbursement-AUM.aum]', [0.0170, 0.0170, 0.0170], PCT)
sp.row('ol_r', 'Other liabilities and provisions / gross AUM', '[BS.ol]/[Disbursement-AUM.aum]', [0.0180, 0.0180, 0.0180], PCT)

# ------------------------------------------------------------------ PL
pl.head('Rs crore')
pl.row('il', 'Interest on loans', [1029.331, 1439.992, 1710.922], '[Segment Profile.yld]*[Disbursement-AUM.avgaum]')
pl.row('tri', 'Treasury income (deposits, G-sec, mutual fund gains)', [49.176, 57.752, 68.358], '[Segment Profile.try]*[Segment Profile.tr~]')
pl.row('isd', 'Other interest income', [0.762, 1.801, 2.016], [2.2, 2.4, 2.6])
pl.row('fee', 'Fee and commission income (incl. servicing fee)', [31.934, 35.255, 39.885], '[Segment Profile.fee_r]*[Disbursement-AUM.avgaum]')
pl.row('dg', 'Gain on derecognition (direct assignment)', [0.0, 15.879, 23.030], '[Segment Profile.dg_v]')
pl.row('oi', 'Other income', [6.290, 6.721, 4.393], [2.0, 2.0, 2.0])
pl.row('ti', 'Total income', 'SUM([il],[tri],[isd],[fee],[dg],[oi])', 'SUM([il],[tri],[isd],[fee],[dg],[oi])', bold=True)
pl.gap()
pl.row('f_ncd', 'Interest - NCD + CP', [25.353, 48.084, 70.727], f"[Segment Profile.c_ncd]*{avg('Segment Profile.bncd')}")
pl.row('f_sec', 'Interest - securitisation', [14.163, 77.270, 79.841], f"[Segment Profile.c_sec]*{avg('Segment Profile.bsec')}")
pl.row('f_tl', 'Interest - term loans and others', [271.715, 354.462, 426.816], f"[Segment Profile.c_tl]*{avg('Segment Profile.btl')}")
pl.row('f_lease', 'Interest - lease liabilities', [3.185, 3.276, 2.757], [3.3, 3.6, 3.9])
pl.row('fc', 'Finance costs', '[f_ncd]+[f_sec]+[f_tl]+[f_lease]', '[f_ncd]+[f_sec]+[f_tl]+[f_lease]', bold=True)
pl.row('fx', 'Fee and commission expense', [4.352, 2.305, 2.977], '[Segment Profile.fx_r]*[Disbursement-AUM.avgaum]')
pl.row('nii', 'Net interest income (interest on loans less finance cost ex lease)', '[il]-([fc]-[f_lease])', '[il]-([fc]-[f_lease])')
pl.row('nti', 'Net total income', '[ti]-[fc]-[fx]', '[ti]-[fc]-[fx]', bold=True)
pl.gap()
pl.row('emp', 'Employee expense', [291.610, 407.110, 492.979], '[opx]*[Segment Profile.emp_s]')
pl.row('dep', 'Depreciation and amortisation', [23.563, 28.894, 30.223], '[opx]*[Segment Profile.dep_s]')
pl.row('oth', 'Other expenses', [70.422, 76.333, 98.131], '[opx]-[emp]-[dep]')
pl.row('opx', 'Operating expenses', '[emp]+[dep]+[oth]', '[Segment Profile.opx_r]*[Disbursement-AUM.avgaum]', bold=True)
pl.row('ppop', 'Pre-provision operating profit', '[nti]-[opx]', '[nti]-[opx]', bold=True)
pl.row('imp', 'Impairment (credit cost)', [90.166, 171.342, 208.070], '[Asset Quality.cc]*[Disbursement-AUM.avgaum]')
pl.row('pbt', 'Profit before tax', '[ppop]-[imp]', '[ppop]-[imp]', bold=True)
pl.row('tax', 'Tax', [77.912, 93.212, 105.688], '[pbt]*[Segment Profile.tax_r]')
pl.row('pat', 'Profit after tax', '[pbt]-[tax]', '[pbt]-[tax]', bold=True)
pl.row('patg', 'PAT growth', [None, '[pat]/[pat~]-1', '[pat]/[pat~]-1'], '[pat]/[pat~]-1', PCT)
pl.gap()
pl.row('shc', 'Shares outstanding, closing (crore)', [12.7519, 13.1284, 13.1284], ['[shc~]+[IPO Valuation.newsh@B]', '[shc~]', '[shc~]'], RS)
pl.row('shw', 'Weighted average shares (crore)', [12.870, 13.151, 13.127], ['[shc~]+[IPO Valuation.newsh@B]*[IPO Valuation.wt@B]', '[shc]', '[shc]'], RS)
pl.row('eps', 'EPS (Rs)', [19.04, 22.44, 25.17], '[pat]/[shw]', RS, bold=True)
pl.row('dps', 'Dividend per share (Rs)', [0, 0, 0], [0, 0, 0], RS)
pl.note('Share capital history: weighted shares for FY24A-26A are implied by reported basic EPS. IPO shares assumed allotted mid-December 2026.')

# ------------------------------------------------------------------ BS
bs.head('Rs crore')
bs.sec('Liabilities and equity')
bs.row('sc', 'Equity share capital', [127.519, 131.364, 131.364], ['[sc~]+[IPO Valuation.newsh@B]*10', '[sc~]', '[sc~]'])
bs.row('oe', 'Reserves and other equity', [2202.035, 2651.811, 2995.514], '[oe~]+[PL.pat]+[ipo]-[PL.dps]*[PL.shc]')
bs.row('ipo', 'Memo: IPO premium net of issue costs (in reserves)', [0, 0, 0], ['[IPO Valuation.fresh@B]-[IPO Valuation.cost@B]-[IPO Valuation.newsh@B]*10', 0, 0])
bs.row('nw', 'Net worth', '[sc]+[oe]', '[sc]+[oe]', bold=True)
bs.row('bor', 'Borrowings (incl. debt securities)', [3995.807, 5629.242, 7374.097], '[Segment Profile.bor_r]*[Disbursement-AUM.aum]')
bs.row('ol', 'Other liabilities and provisions', [96.232, 103.210, 132.675], '[Segment Profile.ol_r]*[Disbursement-AUM.aum]')
bs.row('tle', 'Total liabilities and equity', '[nw]+[bor]+[ol]', '[nw]+[bor]+[ol]', bold=True)
bs.sec('Assets')
bs.row('loans', 'Loans (net of ECL)', [5634.549, 7187.878, 8933.425], '[Disbursement-AUM.aum]-[Asset Quality.ecl]')
bs.row('inv', 'Investments', [0.0, 170.695, 160.272], '[Segment Profile.inv_r]*[Disbursement-AUM.aum]')
bs.row('fa', 'Fixed assets and intangibles', [55.115, 51.938, 42.038], '[Segment Profile.fa_r]*[Disbursement-AUM.aum]')
bs.row('oa', 'Other assets (incl. deferred tax)', [72.510, 147.488, 197.203], '[Segment Profile.oa_r]*[Disbursement-AUM.aum]')
bs.row('cash', 'Cash and bank balances (forecast: balancing figure)', [659.419, 957.628, 1300.712], '[tle]-[loans]-[inv]-[fa]-[oa]')
bs.row('ta', 'Total assets', '[loans]+[inv]+[fa]+[oa]+[cash]', '[loans]+[inv]+[fa]+[oa]+[cash]', bold=True)
bs.row('chk', 'CHECK: assets - liabilities and equity', 'ROUND([ta]-[tle],2)', 'ROUND([ta]-[tle],2)', RS)
bs.row(None, 'Liquid assets (cash + investments) / total assets', '([cash]+[inv])/[ta]', '([cash]+[inv])/[ta]', PCT)
bs.gap()
bs.row('bvps', 'Book value per share (Rs)', '[nw]/[PL.shc]', '[nw]/[PL.shc]', RS)
bs.row('ns3', 'Net Stage 3 loans', '[Asset Quality.s3]-[Asset Quality.p3]', '[Asset Quality.s3]-[Asset Quality.p3]')
bs.row('abvps', 'Adjusted book value per share (Rs, net of net Stage 3)', '([nw]-[ns3])/[PL.shc]', '([nw]-[ns3])/[PL.shc]', RS)

# ------------------------------------------------------------------ Asset quality
aq.head('Rs crore')
aq.row('g3r', 'Gross Stage 3 (GNPA) %', '[s3]/[Disbursement-AUM.aum]', [0.0240, 0.0245, 0.0245], PCT)
aq.row('g2r', 'Stage 2 %', '[s2]/[Disbursement-AUM.aum]', [0.0155, 0.0160, 0.0160], PCT)
aq.row('s1', 'Stage 1 gross loans', [5538.078, 7064.874, 8771.578], '[Disbursement-AUM.aum]-[s2]-[s3]')
aq.row('s2', 'Stage 2 gross loans', [83.112, 121.691, 136.315], '[Disbursement-AUM.aum]*[g2r]')
aq.row('s3', 'Stage 3 gross loans', [102.597, 162.078, 226.400], '[Disbursement-AUM.aum]*[g3r]')
aq.row('c1', 'Stage 1 ECL coverage', '[p1]/[s1]', [0.0084, 0.0084, 0.0084], PCT)
aq.row('c2', 'Stage 2 ECL coverage', '[p2]/[s2]', [0.1850, 0.1850, 0.1850], PCT)
aq.row('c3', 'Stage 3 provision coverage (PCR)', '[p3]/[s3]', [0.4700, 0.4700, 0.4700], PCT)
aq.row('p1', 'ECL - Stage 1', [23.297, 53.886, 76.713], '[s1]*[c1]')
aq.row('p2', 'ECL - Stage 2', [11.424, 24.993, 22.624], '[s2]*[c2]')
aq.row('p3', 'ECL - Stage 3', [54.517, 81.886, 101.531], '[s3]*[c3]')
aq.row('ecl', 'Total ECL', '[p1]+[p2]+[p3]', '[p1]+[p2]+[p3]', bold=True)
aq.row('nnpa', 'Net Stage 3 (NNPA) %', '([s3]-[p3])/([Disbursement-AUM.aum]-[p3])', '([s3]-[p3])/([Disbursement-AUM.aum]-[p3])', PCT)
aq.row('cc', 'Credit cost / average gross AUM', [0.0199, '[PL.imp]/[Disbursement-AUM.avgaum]', '[PL.imp]/[Disbursement-AUM.avgaum]'], [0.0178, 0.0192, 0.0192], PCT)
aq.row('wo', 'Implied net write-off (charge less ECL build)', [None, '[PL.imp]-([ecl]-[ecl~])', '[PL.imp]-([ecl]-[ecl~])'], '[PL.imp]-([ecl]-[ecl~])')
aq.row(None, 'Net write-off / average gross AUM', [None, '[wo]/[Disbursement-AUM.avgaum]', '[wo]/[Disbursement-AUM.avgaum]'], '[wo]/[Disbursement-AUM.avgaum]', PCT)
aq.note('H1FY27 credit cost was 1.58% on this basis (GNPA 2.34%, PCR 47%), helped by Rs 14.9 cr recoveries. FY28E-29E allow for seasoning of the young used CV and home books. '
        'FY24A credit cost is the RHP figure on quarterly average AUM.', 30)

# ------------------------------------------------------------------ Capital
ca.head('Rs crore')
ca.row('ded', 'Deductions from net worth for Tier I, %', '1-[t1]/[BS.nw]', [0.125, 0.120, 0.115], PCT)
ca.row('t1', 'Tier I capital', [2186.885, 2500.656, 2769.442], '[BS.nw]*(1-[ded])')
ca.row('t2', 'Tier II capital', [0, 0, 0], [0, 0, 0])
ca.row('rwr', 'Risk weighted assets / total assets', '[rwa]/[BS.ta]', [0.80, 0.80, 0.80], PCT)
ca.row('rwa', 'Risk weighted assets', [5270.600, 6612.404, 8343.695], '[BS.ta]*[rwr]')
ca.row('crar', 'CRAR %', '([t1]+[t2])/[rwa]', '([t1]+[t2])/[rwa]', PCT, bold=True)
ca.row('lev', 'Total assets / net worth (x)', '[BS.ta]/[BS.nw]', '[BS.ta]/[BS.nw]', X)
ca.row('de', 'Debt / equity (x)', '[BS.bor]/[BS.nw]', '[BS.bor]/[BS.nw]', X)
ca.note('Regulatory minimum CRAR 15% (Tier I 10%). Sep-26 actual 29.1%, all Tier I. No further capital raise modelled; no dividend assumed (none paid in FY24-H1FY27).')

# ------------------------------------------------------------------ Ratios (Rs million)
rt.ws['A3'] = 'CMP / issue price (Rs) - change here'
rt.ws['A3'].font = font(bold=True)
rt.ws['B3'] = CMP
rt.ws['B3'].font = font(bold=True, color='0000FF')
rt.ws['B3'].fill = INFILL
rt.ws['A4'] = 'Absolute figures on THIS TAB ONLY are in Rs million (Rs crore x 10).'
rt.ws['A4'].font = font(italic=True, color='595959')
rt.r = 6


def both(sh, key, label, tmpl, fmt=NUM, bold=False, hist=None):
    sh.row(key, label, hist if hist is not None else tmpl, tmpl, fmt, bold)


def prior(sh, key, label, tmpl, fmt=PCT, first=None, bold=False):
    sh.row(key, label, [first, tmpl, tmpl], tmpl, fmt, bold)


rt.head('Profit and loss (Rs mn)')
for k, n, f in [('r_int', 'Interest income', '([PL.il]+[PL.isd])*10'), ('r_fc', 'Finance costs', '[PL.fc]*10'),
                ('r_nii', 'Net interest income', '[PL.nii]*10'), ('r_nti', 'Net total income', '[PL.nti]*10'), ('r_opx', 'Operating expenses', '[PL.opx]*10'),
                ('r_ppop', 'PPOP', '[PL.ppop]*10'), ('r_imp', 'Impairment', '[PL.imp]*10'), ('r_pbt', 'Profit before tax', '[PL.pbt]*10'), ('r_pat', 'Profit after tax', '[PL.pat]*10')]:
    both(rt, k, n, f)
rt.head('Balance sheet (Rs mn)')
for k, n, f in [('r_nw', 'Net worth', '[BS.nw]*10'), ('r_bor', 'Borrowings', '[BS.bor]*10'), ('r_loans', 'Net loans', '[BS.loans]*10'),
                ('r_aum', 'Gross AUM', '[Disbursement-AUM.aum]*10'), ('r_ta', 'Total assets', '[BS.ta]*10')]:
    both(rt, k, n, f)
rt.head('Growth (YoY)')
for k, n in [('r_nii', 'Net interest income'), ('r_nti', 'Net total income'), ('r_ppop', 'PPOP'), ('r_pat', 'PAT'), ('r_aum', 'Gross AUM'), ('r_bor', 'Borrowings'), ('r_nw', 'Net worth')]:
    prior(rt, None, n, f'[{k}]/[{k}~]-1')
rt.head('Margins and efficiency')
prior(rt, 'r_yld', 'Yield on average gross AUM', '[Segment Profile.yld]', first='[Segment Profile.yld]')
prior(rt, 'r_cof', 'Cost of borrowings', '[Segment Profile.cof]', first='[Segment Profile.cof]')
prior(rt, None, 'Spread', '[r_yld]-[r_cof]', first='[r_yld]-[r_cof]')
prior(rt, 'r_nim', 'NIM (NII / average gross AUM)', '[PL.nii]/[Disbursement-AUM.avgaum]', first=0.1583)
both(rt, None, 'Cost to net total income', '[PL.opx]/[PL.nti]', PCT)
prior(rt, None, 'Opex / average gross AUM', '[PL.opx]/[Disbursement-AUM.avgaum]', first='[PL.opx]/[Disbursement-AUM.avgaum]')
rt.head('Return decomposition (% of average total assets)')
for k, n, f in [('d_nii', 'Net interest income', '[PL.nii]'), ('d_oth', 'Other net income', '([PL.nti]-[PL.nii])'), ('d_opx', 'less: Operating expenses', '[PL.opx]'),
                ('d_imp', 'less: Credit cost', '[PL.imp]'), ('d_tax', 'less: Tax', '[PL.tax]')]:
    prior(rt, k, n, f"{f}/{avg('BS.ta')}")
prior(rt, 'roa', 'Return on average assets (RoA)', '[d_nii]+[d_oth]-[d_opx]-[d_imp]-[d_tax]', first=0.0468, bold=True)
prior(rt, 'lev', 'Leverage (average assets / average net worth)', f"{avg('BS.ta')}/{avg('BS.nw')}", X)
prior(rt, 'roe', 'Return on average equity (RoE)', '[roa]*[lev]', first=0.1227, bold=True)
rt.note('FY24A returns and NIM are RHP figures on quarterly averages; FY25A onwards use opening-closing averages, so they differ slightly from the RHP.')
rt.head('Per share and valuation')
both(rt, 'r_eps', 'EPS (Rs)', '[PL.eps]', RS)
both(rt, 'r_bv', 'Book value per share (Rs)', '[BS.bvps]', RS)
both(rt, 'r_abv', 'Adjusted book value per share (Rs)', '[BS.abvps]', RS)
both(rt, 'r_pe', 'P/E at price in B3', '$B$3/[r_eps]', X)
both(rt, 'r_pb', 'P/BV at price in B3', '$B$3/[r_bv]', X)
both(rt, 'r_pabv', 'P/ABV at price in B3', '$B$3/[r_abv]', X)
both(rt, 'r_mc', 'Market cap at price in B3 (Rs crore, post-issue shares)', '$B$3*[PL.shc@G]', NUM)
rt.note('FY24A-26A multiples use pre-issue book and shares; FY27E onwards include the IPO proceeds.')

# ------------------------------------------------------------------ IPO valuation
iv.ws.column_dimensions['A'].width = 62
iv.head('Offer', ['Value'])


def one(key, label, val, fmt=NUM, bold=False):
    isf = isinstance(val, str) and '[' in val
    iv.row(key, label, [val], None, fmt, bold, cols=['B'])
    if not isf:
        iv.ws[f'B{iv.k[key]}'].fill = INFILL


one('floor', 'Floor price (Rs)', 333, RS)
one('cap', 'Cap price (Rs)', 351, RS)
one('price', 'Price assumed for share issue (Rs)', 351, RS)
one('fresh', 'Fresh issue (Rs crore)', 900)
one('cost', 'Issue costs borne by company (Rs crore, assumed 4% - not yet disclosed)', 36)
one('newsh', 'New shares (crore)', '[fresh]/[price]', RS)
one('wt', 'Fraction of FY27 the new shares are outstanding', 0.29, RS)
one('ofs', 'Offer for sale (Rs crore, at price)', '0.8078966*[price]')
one('mcap', 'Post-issue market cap at price (Rs crore)', '[price]*[PL.shc@E]', bold=True)
iv.gap()
YH = ['FY26A', 'FY27E', 'FY28E', 'FY29E']
for label, px in [('Multiples at floor Rs 333', 'floor'), ('Multiples at cap Rs 351', 'cap')]:
    iv.head(label, YH)
    sfx = px
    for n, tm in [('P/E (post-issue market cap / PAT)', f'[{px}@B]*[PL.shc@E]/[PL.pat@{{c}}]'),
                  ('P/BV', None), ('P/ABV', None)]:
        cells = []
        for c, src in zip(['B', 'C', 'D', 'E'], ['D', 'E', 'F', 'G']):
            if n.startswith('P/E'):
                cells.append(f'[{px}@B]*[PL.shc@E]/[PL.pat@{src}]')
            else:
                key = 'nw' if n == 'P/BV' else 'abv'
                if src == 'D':  # FY26A pro forma for the issue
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
for m in [1.0, 1.25, 1.5, 1.75, 2.0]:
    r = iv.r
    iv.row(None, f'At {m:.2f}x', [m, '=B%d*%s' % (r, '[BS.abvps@F]'), '=C%d/%s-1' % (r, '[cap@B]')], None, X, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = RS
    iv.ws[f'D{r}'].number_format = PCT
iv.note('A sensitivity only; no target price or recommendation is set in this model.')
iv.gap()
iv.head('Sensitivity of FY28E PAT (+25 bp change)', ['PAT change (Rs cr)', '% of FY28E PAT', 'RoE change'])
for n, base in [('Yield on loans +25 bp', '[Disbursement-AUM.avgaum@F]'), ('Cost of borrowings +25 bp', '-AVERAGE([BS.bor@E],[BS.bor@F])'),
                ('Credit cost +25 bp', '-[Disbursement-AUM.avgaum@F]'), ('Opex ratio +25 bp', '-[Disbursement-AUM.avgaum@F]')]:
    r = iv.r
    iv.row(None, n, ['=0.0025*%s*(1-[Segment Profile.tax_r@F])' % base.replace('-', '-1*', 1) if base.startswith('-') else '=0.0025*%s*(1-[Segment Profile.tax_r@F])' % base,
                     '=B%d/[PL.pat@F]' % r, '=B%d/AVERAGE([BS.nw@E],[BS.nw@F])' % r], None, NUM, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = PCT
    iv.ws[f'D{r}'].number_format = PCT

# ------------------------------------------------------------------ Half-yearly
HH = ['H1FY26A', 'H2FY26A', 'H1FY27A', 'H2FY27E (implied)']
HC = ['B', 'C', 'D', 'E']
hy.head('Rs crore', HH)


def hrow(key, label, h1p, fyref, h1, h2f, fmt=NUM, bold=False):
    """h1p = H1FY26, fyref = FY26 column ref, h1 = H1FY27, h2f = FY27E less H1FY27."""
    hy.row(key, label, [h1p, fyref, h1, h2f], None, fmt, bold, cols=HC)


data = [('il', 'Interest on loans', 815.932, 1024.011, '[PL.il@{y}]'),
        ('oin', 'Other income lines', 54.772, 70.850, '([PL.ti@{y}]-[PL.il@{y}])'),
        ('fc', 'Finance costs', 278.465, 353.277, '[PL.fc@{y}]'),
        ('fx', 'Fee expense', 1.256, 2.106, '[PL.fx@{y}]'),
        ('opx', 'Operating expenses', 300.939, 382.333, '[PL.opx@{y}]'),
        ('imp', 'Impairment', 120.011, 77.963, '[PL.imp@{y}]'),
        ('tax', 'Tax', 40.728, 70.001, '[PL.tax@{y}]')]
for k, n, h1p, h1, src in data:
    hrow(k, n, h1p, '%s-[%s@B]' % (src.format(y='D'), k), h1, '%s-[%s@D]' % (src.format(y='E'), k))
for c_key, n, f in [('ppop', 'PPOP', '[il]+[oin]-[fc]-[fx]-[opx]'), ('pat', 'Profit after tax', '[il]+[oin]-[fc]-[fx]-[opx]-[imp]-[tax]')]:
    hy.row(c_key, n, [f] * 4, None, NUM, True, cols=HC)
hy.gap()
hrow('dis', 'Disbursements', 1833.346, '[Disbursement-AUM.dis@D]-[dis@B]', 2933.034, '[Disbursement-AUM.dis@E]-[dis@D]')
hrow('aum', 'Gross AUM (closing)', 7900.606, '[Disbursement-AUM.aum@D]', 10547.007, '[Disbursement-AUM.aum@E]')
hrow('avg', 'Average gross AUM (half-year)', '(%s+[aum])/2' % '[Disbursement-AUM.aum@C]', '([aum~]+[aum])/2', '([aum~]+[aum])/2', '([aum~]+[aum])/2')
for n, f in [('Yield on loans (annualised)', '2*[il]/[avg]'), ('Opex / average AUM (annualised)', '2*[opx]/[avg]'), ('Credit cost (annualised)', '2*[imp]/[avg]'), ('PAT / average AUM (annualised)', '2*[pat]/[avg]')]:
    hy.row(None, n, [f] * 4, None, PCT, cols=HC)
hy.row(None, 'PAT growth over same half of prior year', [None, None, '[pat]/[pat@B]-1', '[pat]/[pat@C]-1'], None, PCT, cols=HC)
hy.note('H2FY27E is the FY27E forecast less the H1FY27 actual; use it to judge whether the full-year forecast is realistic.')

# ------------------------------------------------------------------ Executive summary
es.ws.merge_cells('A2:G2')
es.ws['A2'] = ('Built from the RHP dated 3-Dec-2026. FY24A-FY26A are restated actuals; FY27E-FY29E are house estimates. The company gives no guidance in the offer documents.')
es.ws['A2'].font = font(italic=True, color='595959')
es.r = 4
es.sec('1. Snapshot')
for a, b in [('Business', 'Diversified retail NBFC (middle layer), Chennai: rural business loans, affordable home, used CV, unsecured working capital'),
             ('Franchise', '466 branches, 10 states, 2.58 lakh customers; Tamil Nadu 42% of AUM (Sep-26)'),
             ('AUM', 'Rs 10,547 cr at Sep-26, +33.5% YoY; 94% secured'),
             ('Asset quality', 'Gross Stage 3 2.34%, net 1.25%, PCR 47% (Sep-26)'),
             ('Capital / rating', 'CRAR 29.1% (all Tier I); CARE AA- Stable'),
             ('Ownership', 'No identifiable promoter; Norwest, Kedaara, BII, founder D. Arulmany, Lok, Multiples'),
             ('Offer', 'Rs 333-351; fresh Rs 900 cr + OFS; 9-11 Dec 2026')]:
    es.ws.cell(es.r, 1, a).font = font(bold=True)
    es.ws.merge_cells(start_row=es.r, start_column=2, end_row=es.r, end_column=7)
    c = es.ws.cell(es.r, 2, b)
    c.font = font()
    c.alignment = Alignment(wrap_text=True, vertical='top')
    es.r += 1
es.gap()
es.head('2. Output summary (live-linked, Rs crore)')
for n, src, fmt in [('Gross AUM', 'Disbursement-AUM.aum', NUM), ('AUM growth', 'Disbursement-AUM.aumg', PCT), ('Disbursements', 'Disbursement-AUM.dis', NUM),
                    ('Net interest income', 'PL.nii', NUM), ('PPOP', 'PL.ppop', NUM), ('Profit after tax', 'PL.pat', NUM), ('Net worth', 'BS.nw', NUM),
                    ('NIM (on average AUM)', 'Ratios.r_nim', PCT), ('Credit cost', 'Asset Quality.cc', PCT), ('RoA', 'Ratios.roa', PCT), ('RoE', 'Ratios.roe', PCT),
                    ('Gross Stage 3', 'Asset Quality.g3r', PCT), ('CRAR', 'Capital Adequacy.crar', PCT), ('EPS (Rs)', 'PL.eps', RS), ('BVPS (Rs)', 'BS.bvps', RS),
                    ('P/E at issue price (x)', 'Ratios.r_pe', X), ('P/BV at issue price (x)', 'Ratios.r_pb', X)]:
    es.row(None, n, f'[{src}]', f'[{src}]', fmt)
es.row(None, 'CHECK: balance sheet difference', '[BS.chk]', '[BS.chk]', RS)
es.note('Yellow cells on the driver tabs are forecast inputs. FY24A-26A multiples use pre-issue figures.')

resolve()
for ws in wb.worksheets:
    ws.freeze_panes = 'B3' if ws.title != 'Executive Summary' else None
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved', OUT)
