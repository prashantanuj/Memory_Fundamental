"""Builds the InCred Holdings model (house 9-tab NBFC pattern + IPO Valuation). Rerun regenerates the file.
Source of actuals: RHP dated 2-Dec-2026 (see ..\\02 Data Collection). Rs crore; Ratios tab in Rs million."""
import os
import re
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, 'InCred Holdings - Financial Model.xlsx')

CMP = 130.0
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


# =====================================================================================
es = S('Executive Summary', 'INCRED HOLDINGS LTD - IPO FINANCIAL MODEL - EXECUTIVE SUMMARY', (62, 14, 14, 14, 14, 14, 14))
rt = S('Ratios', 'INCRED HOLDINGS - RATIO ANALYSIS')
sp = S('Segment Profile', 'YIELD, FUNDING AND COST DRIVERS')
pl = S('PL', 'PROFIT AND LOSS (Rs crore)')
bs = S('BS', 'BALANCE SHEET (Rs crore)')
da = S('Disbursement-AUM', 'DISBURSEMENT-LED AUM BUILD (Rs crore)')
hy = S('Half-Yearly', 'HALF-YEARLY VIEW (Rs crore) - the RHP gives half-years, not quarters')
aq = S('Asset Quality', 'ASSET QUALITY (Rs crore)')
ca = S('Capital Adequacy', 'CAPITAL ADEQUACY (Rs crore) - InCred Financial Services (lending subsidiary)')
iv = S('IPO Valuation', 'IPO TERMS AND VALUATION')

SEG = [('p', 'Personal loans'), ('s', 'Student loans'), ('b', 'Secured business loans'), ('m', 'Specialised MSME'), ('f', 'Lending to financial institutions')]
ALL = SEG + [('o', 'Others (discontinued, inter-corporate deposits)')]
SUMD = '+'.join(f'[d_{k}]' for k, _ in SEG)
SUMA = '+'.join(f'[a_{k}]' for k, _ in ALL)

# ------------------------------------------------------------------ Disbursement-AUM
da.head('Rs crore')
da.sec('1. Disbursements (FY27E-29E: growth input)')
dis_h = {'p': [3774.66, 5057.66, 6324.20], 's': [902.26, 1011.80, 529.54], 'b': [225.29, 472.71, 966.10], 'm': [1031.15, 958.00, 1094.52], 'f': [779.48, 798.45, 1039.18]}
dis_g = {'p': [0.35, 0.23, 0.20], 's': [0.20, 0.25, 0.20], 'b': [0.55, 0.30, 0.25], 'm': [0.25, 0.18, 0.16], 'f': [-0.13, 0.12, 0.10]}
for k, n in SEG:
    da.row('g_' + k, f'{n} - disbursement growth', [None, f'[d_{k}]/[d_{k}~]-1', f'[d_{k}]/[d_{k}~]-1'], dis_g[k], PCT)
    da.row('d_' + k, f'{n} - disbursements', dis_h[k], f'[d_{k}~]*(1+[g_{k}])')
da.row('dis', 'Total disbursements', SUMD, SUMD, bold=True)
da.row(None, 'Total disbursement growth', [0.3061, '[dis]/[dis~]-1', '[dis]/[dis~]-1'], '[dis]/[dis~]-1', PCT)
da.gap()
da.sec('2. AUM roll-forward: opening + disbursement - repayments and write-offs')
aum_h = {'p': [3916.215, 6172.603, 8908.338], 's': [1931.782, 2942.184, 3189.239], 'b': [668.365, 892.755, 1546.610],
         'm': [1052.937, 1085.139, 1248.173], 'f': [816.431, 819.462, 971.429], 'o': [653.014, 672.931, 17.196]}
runoff = {'p': [0.59, 0.59, 0.59], 's': [0.15, 0.16, 0.17], 'b': [0.25, 0.25, 0.25], 'm': [0.82, 0.82, 0.82], 'f': [1.10, 1.10, 1.10]}
for k, n in SEG:
    da.row('ro_' + k, f'{n} - run-off, % of opening AUM', [None, f'([a_{k}~]+[d_{k}]-[a_{k}])/[a_{k}~]', f'([a_{k}~]+[d_{k}]-[a_{k}])/[a_{k}~]'], runoff[k], PCT)
    da.row('a_' + k, f'{n} - closing AUM', aum_h[k], f'[a_{k}~]*(1-[ro_{k}])+[d_{k}]')
da.row('a_o', 'Others - closing AUM (input)', aum_h['o'], [160, 150, 140])
da.row('aum', 'Total AUM (on-book + off-book)', SUMA, SUMA, bold=True)
da.row('aumg', 'AUM growth', [0.4900, '[aum]/[aum~]-1', '[aum]/[aum~]-1'], '[aum]/[aum~]-1', PCT)
da.row('avgaum', 'Average AUM (opening-closing)', [7554.45, avg('aum'), avg('aum')], avg('aum'))
da.row('onb', 'On-book share of AUM', ['[gl]/[aum]'] * 3, [0.91, 0.91, 0.91], PCT)
da.row('gl', 'Gross on-book loans', [7449.244, 10777.954, 14136.249], '[aum]*[onb]', bold=True)
da.note('FY24A average AUM is derived from the RHP net interest margin (monthly averages); FY23 segment balances are not in the RHP.')
da.gap()
da.sec('3. AUM mix')
for k, n in ALL:
    da.row('m_' + k, n, f'[a_{k}]/[aum]', f'[a_{k}]/[aum]', PCT)
da.gap()
da.sec('4. Franchise')
da.row('br', 'Branches', [53, 141, 166], '[br~]+[bradd]', INT)
da.row('bradd', 'Branch additions', [None, '[br]-[br~]', '[br]-[br~]'], [25, 20, 20], INT)
da.row('emp_n', 'Employees', [1713, 2652, 3113], '[emp_n~]*(1+[empg])', INT)
da.row('empg', 'Employee growth', [None, '[emp_n]/[emp_n~]-1', '[emp_n]/[emp_n~]-1'], [0.18, 0.15, 0.13], PCT)
da.row(None, 'AUM per branch', '[aum]/[br]', '[aum]/[br]')
da.note('Drivers: H1FY27 disbursements were Rs 6,222 cr (+48% YoY) and AUM Rs 18,099 cr (+31% YoY). FY27E AUM growth of about 31% keeps that pace; growth then slows as the base rises. '
        'Run-off rates follow FY25A-H1FY27 experience; student loan run-off rises as moratoriums end.', 40)

# ------------------------------------------------------------------ Segment Profile (drivers)
sp.head('Drivers')
sp.sec('1. Portfolio yield build (drives interest on loans)')
dy = {'p': [0.2278, 0.2287, 0.2205, 0.2220, 0.2200, 0.2180], 's': [0.1388, 0.1347, 0.1298, 0.1250, 0.1240, 0.1230],
      'b': [0.1209, 0.1323, 0.1518, 0.1550, 0.1530, 0.1520], 'm': [0.1477, 0.1475, 0.1497, 0.1500, 0.1490, 0.1480], 'f': [0.1197, 0.1202, 0.1142, 0.1200, 0.1200, 0.1190]}
for k, n in SEG:
    sp.row('y_' + k, f'{n} - portfolio yield', dy[k][:3], dy[k][3:], PCT)
sp.row('y_o', 'Others - yield (assumed)', [0.10, 0.10, 0.10], [0.10, 0.10, 0.10], PCT)
mix = '+'.join(f"[y_{k}]*(AVERAGE([Disbursement-AUM.a_{k}~],[Disbursement-AUM.a_{k}]))" for k, _ in ALL)
sp.row('ymix', 'Mix-weighted product yield', [None, f'({mix})/[Disbursement-AUM.avgaum]', f'({mix})/[Disbursement-AUM.avgaum]'], f'({mix})/[Disbursement-AUM.avgaum]', PCT)
sp.row('yprem', 'Gap: booked yield on AUM less product mix (actual = residual)', [None, '[yld]-[ymix]', '[yld]-[ymix]'], [-0.0225, -0.0225, -0.0225], PCT)
sp.row('yld', 'Interest on loans / average AUM', ['[PL.il]/[Disbursement-AUM.avgaum]'] * 3, '[ymix]+[yprem]', PCT, bold=True)
sp.note('Product yields are earned on on-book loans, while the booked ratio is on total AUM including off-book, so it runs about 2 points lower. H1FY27 booked yield was 16.3% annualised (RHP).')
sp.gap()
sp.sec('2. Treasury income')
sp.row('tr', 'Cash, bank balances and investments (closing)', '[BS.cash]+[BS.inv]', '[BS.cash]+[BS.inv]')
sp.row('try', 'Treasury yield (forecast: on opening balance, avoids circularity)', [None, '[PL.tri]/AVERAGE([tr~],[tr])', '[PL.tri]/AVERAGE([tr~],[tr])'], [0.090, 0.065, 0.065], PCT)
sp.note('FY27E rate looks high only because it is applied to the March-2026 balance: the balance roughly doubled by Sep-26 (Rs 2,556 cr).')
sp.gap()
sp.sec('3. Borrowing mix and cost (drives finance cost)')
sp.row('mx_ncd', 'NCD + CP share of borrowings', '[bncd]/[BS.bor]', [0.21, 0.21, 0.21], PCT)
sp.row('mx_sec', 'Securitisation (PTC) share', '[bsec]/[BS.bor]', [0.19, 0.19, 0.19], PCT)
sp.row('bncd', 'NCD + commercial paper (closing)', [969.895, 1775.996, 2302.223], '[BS.bor]*[mx_ncd]')
sp.row('bsec', 'Securitisation (closing)', [33.116, 523.090, 1439.441], '[BS.bor]*[mx_sec]')
sp.row('btl', 'Bank / other term loans and demand loans (closing)', [4014.143, 6059.424, 7226.462], '[BS.bor]-[bncd]-[bsec]')
sp.row('c_ncd', 'Cost - NCD + CP', [None, f"[PL.f_ncd]/{avg('bncd')}", f"[PL.f_ncd]/{avg('bncd')}"], [0.0950, 0.0950, 0.0950], PCT)
sp.row('c_sec', 'Cost - securitisation', [None, f"[PL.f_sec]/{avg('bsec')}", f"[PL.f_sec]/{avg('bsec')}"], [0.0875, 0.0875, 0.0875], PCT)
sp.row('c_tl', 'Cost - term loans', [None, f"[PL.f_tl]/{avg('btl')}", f"[PL.f_tl]/{avg('btl')}"], [0.0895, 0.0900, 0.0900], PCT)
sp.row('cof', 'Blended cost of borrowings (ex lease and other)', [0.1042, f"([PL.fc]-[PL.f_lease])/{avg('BS.bor')}", f"([PL.fc]-[PL.f_lease])/{avg('BS.bor')}"], f"([PL.fc]-[PL.f_lease])/{avg('BS.bor')}", PCT, bold=True)
sp.row(None, 'Spread: booked loan yield less cost of borrowings', '[yld]-[cof]', '[yld]-[cof]', PCT)
sp.note('RHP monthly-average cost of borrowings: 10.42% FY24, 10.08% FY25, 9.90% FY26, 9.41% H1FY27. FY24A here is the RHP figure. No further rate cut assumed.')
sp.gap()
sp.sec('4. Fee, cost and tax drivers')
sp.row('fee_r', 'Fee income / average AUM', '[PL.fee]/[Disbursement-AUM.avgaum]', [0.0160, 0.0155, 0.0155], PCT)
sp.row('dg_v', 'Gain on derecognition (Rs crore)', '[PL.dg]', [16.0, 18.0, 20.0])
sp.row('opx_r', 'Operating expense (employee + D&A + other) / average AUM', '[PL.opx]/[Disbursement-AUM.avgaum]', [0.0535, 0.0515, 0.0495], PCT)
sp.row('emp_s', 'Employee share of operating expense', '[PL.emp]/[PL.opx]', [0.560, 0.560, 0.560], PCT)
sp.row('dep_s', 'D&A share of operating expense', '[PL.dep]/[PL.opx]', [0.047, 0.046, 0.045], PCT)
sp.row('tax_r', 'Effective tax rate', '[PL.tax]/[PL.pbt]', [0.255, 0.255, 0.255], PCT)
sp.note('Operating expense was 5.46% of average AUM in H1FY27. Gradual operating leverage assumed (10-20 bp a year); the offer documents give no guidance.')
sp.gap()
sp.sec('5. Balance sheet drivers')
sp.row('bor_r', 'Borrowings / gross on-book loans', '[BS.bor]/[Disbursement-AUM.gl]', [0.805, 0.810, 0.815], PCT)
sp.row('inv_r', 'Investments / gross loans', '[BS.inv]/[Disbursement-AUM.gl]', [0.055, 0.045, 0.040], PCT)
sp.row('fa_r', 'Property, plant and equipment / gross loans', '[BS.a_ppe]/[Disbursement-AUM.gl]', [0.0030, 0.0028, 0.0026], PCT)
sp.row('oa_r', 'Other assets excl. deferred tax / gross loans', '([BS.oa]-[BS.a_dta])/[Disbursement-AUM.gl]', [0.0220, 0.0220, 0.0220], PCT)
sp.row('ol_r', 'Other liabilities and provisions / gross loans', '[BS.ol]/[Disbursement-AUM.gl]', [0.0270, 0.0270, 0.0270], PCT)


# ------------------------------------------------------------------ PL (house layout)
def yoy(sh, label, key):
    sh.row(None, label, [None, f'[{key}]/[{key}~]-1', f'[{key}]/[{key}~]-1'], f'[{key}]/[{key}~]-1', PCT)


def same(sh, key, label, tmpl, fmt=NUM, bold=False):
    sh.row(key, label, tmpl, tmpl, fmt, bold)


pl.head('Rs crore')
pl.sec('1. Interest Income & Expense')
pl.row('il', 'Interest on loans', [1166.483, 1670.702, 2245.739], '[Segment Profile.yld]*[Disbursement-AUM.avgaum]')
pl.row('tr_int', 'Interest on investments and bank deposits', [27.109, 21.788, 86.152], '[tri]*[tri_sh]')
same(pl, 'int', 'Total Interest Income', '[il]+[tr_int]', bold=True)
yoy(pl, 'Interest Income Growth (%, YoY)', 'int')
pl.row('f_tl', 'Interest on term loans (banks and others), inter-corporate deposits', [335.527, 469.818, 643.963], f"[Segment Profile.c_tl]*{avg('Segment Profile.btl')}")
pl.row('f_ncd', 'Interest on debt securities (NCD + CP)', [107.625, 133.731, 197.193], f"[Segment Profile.c_ncd]*{avg('Segment Profile.bncd')}")
pl.row('f_sec', 'Interest on securitisation (pass-through certificates)', [3.942, 16.558, 75.523], f"[Segment Profile.c_sec]*{avg('Segment Profile.bsec')}")
pl.row('f_lease', 'Interest on lease liabilities and other', [6.162, 7.060, 5.351], [6.0, 6.5, 7.0])
same(pl, 'fc', 'Finance Costs', '[f_tl]+[f_ncd]+[f_sec]+[f_lease]', bold=True)
yoy(pl, 'Finance Costs Growth (%, YoY)', 'fc')
same(pl, 'nii', 'Net Interest Income (NII = Interest Income - Finance Costs)', '[int]-[fc]', bold=True)
yoy(pl, 'NII Growth (%, YoY)', 'nii')
pl.gap()
pl.sec('2. Non-Interest & Other Income')
pl.row('fee', 'Fees & Commission Income', [33.085, 137.379, 215.313], '[Segment Profile.fee_r]*[Disbursement-AUM.avgaum]')
pl.row('fvg', 'Net Gain on Fair Value Changes (incl. dividend)', [13.839, 25.037, 14.570], '[tri]-[tr_int]')
pl.row('dg', 'Net Gain / (Loss) on Derecognition (assignment)', [-5.467, 18.715, -11.848], '[Segment Profile.dg_v]')
pl.row('oi', 'Other Income', [23.430, 20.149, 22.798], [24.0, 27.0, 30.0])
same(pl, 'nonint', 'Total Non-Interest & Other Income', '[fee]+[fvg]+[dg]+[oi]', bold=True)
yoy(pl, 'Non-Interest & Other Income Growth (%, YoY)', 'nonint')
pl.gap()
same(pl, 'nti', 'Net Total Income (NTI = NII + Non-Interest Income)', '[nii]+[nonint]', bold=True)
yoy(pl, 'Net Total Income Growth (%, YoY)', 'nti')
same(pl, 'ti', 'Memo: Total Income (net of derecognition loss)', '[int]+[nonint]')
pl.row('tri', 'Memo: treasury income (interest + fair value gains)', ['[tr_int]+[fvg]'] * 3, '[Segment Profile.try]*[Segment Profile.tr~]')
pl.row('tri_sh', 'Memo: interest share of treasury income', ['[tr_int]/[tri]'] * 3, [0.83, 0.83, 0.83], PCT)
pl.gap()
pl.sec('3. Operating Expenses')
pl.row('emp', 'Employee Benefits Expense', [264.585, 339.310, 427.051], '[opx]*[Segment Profile.emp_s]')
pl.row('dep', 'Depreciation and Amortisation', [18.699, 18.324, 41.526], '[opx]*[Segment Profile.dep_s]')
pl.row('oth', 'Other Expenses', [121.000, 213.789, 303.605], '[opx]-[emp]-[dep]')
pl.row('opx', 'Total Operating Expenditure', '[emp]+[dep]+[oth]', '[Segment Profile.opx_r]*[Disbursement-AUM.avgaum]', bold=True)
yoy(pl, 'Operating Expenditure Growth (%, YoY)', 'opx')
same(pl, 'ci', 'Cost to Net Total Income (%)', '[opx]/[nti]', PCT)
same(pl, None, 'Opex / Average AUM (%)', '[opx]/[Disbursement-AUM.avgaum]', PCT)
pl.gap()
same(pl, 'ppop', 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', '[nti]-[opx]', bold=True)
yoy(pl, 'PPOP Growth (%, YoY)', 'ppop')
pl.gap()
pl.row('imp', 'Impairment on Financial Instruments (credit cost)', [-18.709, 187.777, 305.158], '[Asset Quality.cc]*[Disbursement-AUM.avgaum]', bold=True)
pl.row(None, '  of which: ECL charge', [84.709, 182.217, 215.601])
pl.row(None, '  of which: loans written off', [51.212, 105.132, 137.308])
pl.row(None, '  of which: recovery on loans written off', [-154.630, -99.572, -47.751])
yoy(pl, 'Impairment Growth (%, YoY)', 'imp')
pl.row(None, 'Credit Cost (%) = Impairment / Average AUM', '[Asset Quality.cc]', '[Asset Quality.cc]', PCT)
pl.row('exc', 'Exceptional item (charge)', [20.105, 0, 0], [0, 0, 0])
pl.gap()
same(pl, 'pbt', 'Profit Before Tax (PBT = PPOP - Impairment - Exceptional)', '[ppop]-[imp]-[exc]', bold=True)
yoy(pl, 'PBT Growth (%, YoY)', 'pbt')
pl.row('pbt_r', 'Memo: Profit Before Tax as reported', [399.543, 507.403, 573.354])
pl.row(None, 'CHECK: model PBT - reported (rounding only)', ['ROUND([pbt]-[pbt_r],0)'] * 3, None, RS)
pl.row('ctax', 'Current Tax (forecast: total tax charge)', [7.554, 8.606, 71.648], '[tax]')
pl.row('dtax', 'Deferred Tax charge / (credit)', [82.950, 125.647, 85.974], [0, 0, 0])
pl.row('tax', 'Total Tax Expense', ['[ctax]+[dtax]'] * 3, '[pbt]*[Segment Profile.tax_r]', bold=True)
same(pl, None, 'Effective Tax Rate (%)', '[tax]/[pbt]', PCT)
pl.gap()
same(pl, 'pat', 'Profit After Tax (PAT = PBT - Tax)', '[pbt]-[tax]', bold=True)
pl.row('pat_r', 'Memo: Profit After Tax as reported', [309.039, 373.150, 415.732])
pl.row(None, 'CHECK: model PAT - reported (rounding only)', ['ROUND([pat]-[pat_r],0)'] * 3, None, RS)
pl.row('patg', 'PAT Growth (%, YoY)', [None, '[pat]/[pat~]-1', '[pat]/[pat~]-1'], '[pat]/[pat~]-1', PCT)
pl.row('oci', 'Other Comprehensive Income (net of tax)', [-2.523, -6.825, 9.630], [0, 0, 0])
same(pl, None, 'Total Comprehensive Income', '[pat]+[oci]', bold=True)
pl.gap()
pl.sec('4. Dividend and Per-Share Data')
pl.row('dps', 'Dividend Per Share (Rs, FV Rs 10)', [0, 0, 0], [0, 0, 0], RS)
same(pl, 'divt', 'Equity Dividend for the Year (Rs crore)', '[dps]*[shc]')
same(pl, None, 'Payout Ratio (% of PAT)', '[divt]/[pat]', PCT)
pl.row('shc', 'Period-end Shares Outstanding (crore)', [64.1818, 64.7517, 65.5945], ['67.1061+[IPO Valuation.newsh@B]', '[shc~]', '[shc~]'], RS)
pl.row('shw', 'Weighted Average Shares (crore)', [60.95, 64.23, 65.27], ['66.30+[IPO Valuation.newsh@B]*[IPO Valuation.wt@B]', '[shc]', '[shc]'], RS)
pl.row('eps', 'EPS (Rs) - reported basic (A) / PAT / weighted shares (E)', [5.07, 5.81, 6.37], '[pat]/[shw]', RS, bold=True)
yoy(pl, 'EPS Growth (%, YoY)', 'eps')
pl.note('IPO shares assumed allotted mid-December 2026; pre-issue count 67.11 crore (RHP date, after option exercises). Forecast drivers sit on the Segment Profile and Asset Quality tabs.')


# ------------------------------------------------------------------ BS (house layout, detailed)
def split(sh, key, label, hist, total, bold=False):
    """Forecast sub-line = forecast total x the line's FY26A share of that total."""
    sh.row(key, label, hist, f'[{total}]*[{key}@D]/[{total}@D]', NUM, bold)


bs.head('Rs crore')
bs.sec('Liabilities & Equity')
bs.row('sc', 'Equity Share Capital (FV Rs 10)', [641.818, 647.517, 655.945], ['[PL.shc]*10', '[sc~]', '[sc~]'])
bs.row('sprem', 'Securities Premium', [3649.756, 3684.993, 3776.113], '[sprem~]+[ipo]')
bs.row('statr', 'Special Reserve (Sec 45-IC, RBI Act)', [100.933, 175.367, 264.146], '[statr~]+0.2*[PL.pat]')
bs.row('esop', 'Share Based Payment Reserve', [64.486, 76.828, 97.544], '[esop~]')
bs.row('re', 'Retained Earnings', [-989.082, -690.808, -364.106], '[re~]+0.8*[PL.pat]-[PL.divt]')
bs.row('merg', 'Merger Reserve', [-86.490, -86.490, -86.490], '[merg~]')
bs.row('othr', 'Other Reserves (capital redemption, hedge, OCI)', [5.353, -4.141, 5.831], '[othr~]')
same(bs, 'oe', 'Reserves & Other Equity', '[sprem]+[statr]+[esop]+[re]+[merg]+[othr]', bold=True)
same(bs, 'nw', 'Net Worth', '[sc]+[oe]', bold=True)
bs.row('ipo', 'Memo: IPO premium net of issue costs', [0, 0, 0], ['[IPO Valuation.fresh@B]-[IPO Valuation.cost@B]-[IPO Valuation.newsh@B]*10', 0, 0])
bs.gap()
bs.row('b_ncd', 'Debt Securities (NCD + commercial paper)', [969.895, 1775.996, 2302.223], '[Segment Profile.bncd]')
bs.row('b_bank', 'Term Loans from Banks', [2978.121, 5059.463, 6017.377], '[Segment Profile.btl]-[b_fi]-[b_dem]-[b_icd]')
bs.row('b_fi', 'Term Loans from Other Parties', [695.654, 999.961, 862.534], '[Segment Profile.btl]*[b_fi@D]/[Segment Profile.btl@D]')
bs.row('b_sec', 'Securitisation (pass-through certificates)', [33.116, 523.090, 1439.441], '[Segment Profile.bsec]')
bs.row('b_dem', 'Loans Repayable on Demand', [336.768, 0, 346.551], '[Segment Profile.btl]*[b_dem@D]/[Segment Profile.btl@D]')
bs.row('b_icd', 'Inter-corporate Borrowings', [3.600, 0, 0], [0, 0, 0])
bs.row('bor', 'Total Borrowings', ['[b_ncd]+[b_bank]+[b_fi]+[b_sec]+[b_dem]+[b_icd]'] * 3, '[Segment Profile.bor_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
split(bs, 'l_der', 'Derivative Financial Liabilities', [22.660, 21.453, 45.686], 'ol')
split(bs, 'l_tp', 'Trade Payables', [2.719, 3.231, 8.256], 'ol')
split(bs, 'l_fin', 'Other Financial Liabilities (incl. lease liabilities)', [313.856, 290.886, 301.847], 'ol')
split(bs, 'l_tax', 'Current Tax Liabilities', [0, 1.425, 15.177], 'ol')
split(bs, 'l_prov', 'Provisions', [8.406, 10.672, 17.561], 'ol')
split(bs, 'l_non', 'Other Non-Financial Liabilities', [16.050, 11.087, 14.509], 'ol')
bs.row('ol', 'Other Liabilities & Provisions', ['[l_der]+[l_tp]+[l_fin]+[l_tax]+[l_prov]+[l_non]'] * 3, '[Segment Profile.ol_r]*[Disbursement-AUM.gl]', bold=True)
same(bs, 'tle', 'Total Liabilities & Equity', '[nw]+[bor]+[ol]', bold=True)
bs.gap()
bs.sec('Assets')
same(bs, 'gl', 'Gross Loans (on-book)', '[Disbursement-AUM.gl]')
same(bs, 'less', 'Less: Impairment Loss Allowance (ECL)', '[Asset Quality.ecl]')
bs.row('loans', 'Loans (Net Advances, net of ECL)', ['[gl]-[less]'] * 3, '[gl]-[less]', bold=True)
bs.row('inv', 'Investments', [612.671, 515.124, 469.546], '[Segment Profile.inv_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
bs.row('a_ppe', 'Property, Plant & Equipment (incl. right-of-use)', [50.313, 55.066, 48.543], '[Segment Profile.fa_r]*[Disbursement-AUM.gl]')
bs.row('a_cwip', 'Capital Work-in-Progress', [3.366, 2.302, 1.502], '[a_cwip~]')
bs.row('a_gw', 'Goodwill', [66.456, 66.456, 70.830], '[a_gw~]')
bs.row('a_int', 'Other Intangible Assets', [3.934, 1.899, 45.871], '[a_int~]')
same(bs, 'fa', 'Fixed Assets (incl. goodwill and intangibles)', '[a_ppe]+[a_cwip]+[a_gw]+[a_int]', bold=True)
bs.gap()
split_oa = lambda k, n, h: bs.row(k, n, h, f'([oa]-[a_dta])*[{k}@D]/([oa@D]-[a_dta@D])')
split_oa('a_der', 'Derivative Financial Instruments', [8.789, 8.841, 121.131])
split_oa('a_rec', 'Receivables', [0, 16.803, 11.293])
split_oa('a_ofa', 'Other Financial Assets', [107.130, 121.288, 107.614])
split_oa('a_ctx', 'Current Tax Assets', [46.582, 34.856, 17.444])
bs.row('a_dta', 'Deferred Tax Assets', [394.971, 270.311, 179.592], [100, 80, 70])
split_oa('a_onf', 'Other Non-Financial Assets', [46.420, 78.850, 88.417])
bs.row('oa', 'Other Assets', ['[a_der]+[a_rec]+[a_ofa]+[a_ctx]+[a_dta]+[a_onf]'] * 3, '[Segment Profile.oa_r]*[Disbursement-AUM.gl]+[a_dta]', bold=True)
bs.gap()
split(bs, 'a_cash', 'Cash and Cash Equivalents', [84.970, 669.365, 551.936], 'cash')
split(bs, 'a_obb', 'Other Bank Balances', [83.240, 172.347, 274.495], 'cash')
bs.row('cash', 'Cash & Bank Balances (forecast: balancing item)', ['[a_cash]+[a_obb]'] * 3, '[tle]-[loans]-[inv]-[fa]-[oa]', bold=True)
bs.gap()
same(bs, 'ta', 'Total Assets', '[loans]+[inv]+[fa]+[oa]+[cash]', bold=True)
same(bs, 'iea', 'Interest Earning Assets = Net Loans + Investments', '[loans]+[inv]')
bs.row('ta_r', 'Memo: reported Total Assets', [8767.618, 12500.529, 15720.143])
bs.row('chk', 'CHECK: Total Assets - Total Liabilities & Equity (must = 0)', 'ROUND([ta]-[tle],2)', 'ROUND([ta]-[tle],2)', RS)
bs.row(None, 'CHECK: model Total Assets - reported (rounding only)', ['ROUND([ta]-[ta_r],0)'] * 3, None, RS)
same(bs, None, 'Liquid assets (cash + investments) / Total Assets', '([cash]+[inv])/[ta]', PCT)
bs.gap()
bs.sec('Per-Share Data')
same(bs, 'shm', 'Period-end Shares Outstanding (crore)', '[PL.shc]', RS)
same(bs, 'bvps', 'Book Value per Share (Rs)', '[nw]/[shm]', RS)
same(bs, 'ns3', 'Net Stage 3 Loans', '[Asset Quality.s3]-[Asset Quality.p3]')
same(bs, 'abvps', 'Adjusted Book Value per Share (Rs, net of net Stage 3)', '([nw]-[ns3])/[shm]', RS)
bs.gap()
bs.sec('Borrowing Mix (% of total borrowings)')
for n, k in [('Bank term loans', 'b_bank'), ('NCD + commercial paper', 'b_ncd'), ('Securitisation', 'b_sec'), ('Other term loans', 'b_fi'), ('Repayable on demand', 'b_dem')]:
    same(bs, None, n, f'[{k}]/[bor]', PCT)

# ------------------------------------------------------------------ Asset quality
aq.head('Rs crore')
aq.row('g3r', 'Gross Stage 3 (GNPA) %', '[s3]/[Disbursement-AUM.gl]', [0.0205, 0.0215, 0.0220], PCT)
aq.row('g2r', 'Stage 2 %', '[s2]/[Disbursement-AUM.gl]', [0.0120, 0.0125, 0.0130], PCT)
aq.row('s1', 'Stage 1 gross loans', [7161.722, 10411.176, 13686.049], '[Disbursement-AUM.gl]-[s2]-[s3]')
aq.row('s2', 'Stage 2 gross loans', [128.159, 157.386, 152.968], '[Disbursement-AUM.gl]*[g2r]')
aq.row('s3', 'Stage 3 gross loans', [159.363, 209.392, 297.232], '[Disbursement-AUM.gl]*[g3r]')
aq.row('c1', 'Stage 1 ECL coverage', '[p1]/[s1]', [0.0115, 0.0115, 0.0115], PCT)
aq.row('c2', 'Stage 2 ECL coverage', '[p2]/[s2]', [0.3400, 0.3300, 0.3300], PCT)
aq.row('c3', 'Stage 3 provision coverage (PCR)', '[p3]/[s3]', [0.6500, 0.6500, 0.6500], PCT)
aq.row('p1', 'ECL - Stage 1', [59.894, 112.132, 162.518], '[s1]*[c1]')
aq.row('p2', 'ECL - Stage 2', [33.821, 46.836, 52.311], '[s2]*[c2]')
aq.row('p3', 'ECL - Stage 3', [96.753, 131.965, 189.491], '[s3]*[c3]')
aq.row('ecl', 'Total ECL', '[p1]+[p2]+[p3]', '[p1]+[p2]+[p3]', bold=True)
aq.row('nnpa', 'Net Stage 3 (NNPA) %', '([s3]-[p3])/([Disbursement-AUM.gl]-[p3])', '([s3]-[p3])/([Disbursement-AUM.gl]-[p3])', PCT)
aq.row('cc', 'Credit cost / average AUM', [-0.0025, '[PL.imp]/[Disbursement-AUM.avgaum]', '[PL.imp]/[Disbursement-AUM.avgaum]'], [0.0190, 0.0215, 0.0220], PCT)
aq.row('wo', 'Implied net write-off (charge less ECL build)', [None, '[PL.imp]-([ecl]-[ecl~])', '[PL.imp]-([ecl]-[ecl~])'], '[PL.imp]-([ecl]-[ecl~])')
aq.row(None, 'Net write-off / average AUM', [None, '[wo]/[Disbursement-AUM.avgaum]', '[wo]/[Disbursement-AUM.avgaum]'], '[wo]/[Disbursement-AUM.avgaum]', PCT)
aq.note('H1FY27 credit cost was 1.71% (2.24% excluding the legacy wholesale book, where recoveries helped), GNPA 1.93%, PCR 67%. FY24A was a net write-back on recoveries. '
        'FY28E-29E allow for seasoning of a personal loan book that has grown quickly.', 30)

# ------------------------------------------------------------------ Capital
ca.head('Rs crore')
ca.row('ratio', 'Tier I capital / consolidated net worth', '[t1]/[BS.nw]', [0.86, 0.86, 0.86], PCT)
ca.row('t1', 'Tier I capital', [2621.633, 2946.830, 3681.933], '[BS.nw]*[ratio]')
ca.row('t2', 'Tier II capital', [53.590, 52.400, 0], [0, 0, 0])
ca.row('rwr', 'Risk weighted assets / consolidated total assets', '[rwa]/[BS.ta]', [0.90, 0.90, 0.90], PCT)
ca.row('rwa', 'Risk weighted assets', [8789.434, 11658.726, 14784.468], '[BS.ta]*[rwr]')
ca.row('crar', 'CRAR %', '([t1]+[t2])/[rwa]', '([t1]+[t2])/[rwa]', PCT, bold=True)
ca.row('lev', 'Total assets / net worth (x)', '[BS.ta]/[BS.nw]', '[BS.ta]/[BS.nw]', X)
ca.row('de', 'Debt / equity (x)', '[BS.bor]/[BS.nw]', '[BS.bor]/[BS.nw]', X)
ca.note('Regulatory minimum CRAR 15% (Tier I 10%). Sep-26 actual 24.0%, all Tier I. Fresh issue money goes to the lending subsidiary. No dividend assumed (none declared in FY24-H1FY27).')

# ------------------------------------------------------------------ Ratios (house layout, Rs million)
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
    """Needs a previous year: FY24A is blank unless the RHP gives the figure."""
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
    prior(None, n, f'IFERROR([{k}]/[{k}~]-1,"n/m")')
rt.gap()
rt.sec('Asset Quality')
rt.row(None, 'Gross Stage 3 / GNPA (%)', '[Asset Quality.g3r]', '[Asset Quality.g3r]', PCT)
rt.row(None, 'Net Stage 3 / NNPA (%)', '[Asset Quality.nnpa]', '[Asset Quality.nnpa]', PCT)
rt.row(None, 'Stage 2 (%)', '[Asset Quality.g2r]', '[Asset Quality.g2r]', PCT)
rt.row(None, 'Provision Coverage Ratio, PCR (%)', '[Asset Quality.c3]', '[Asset Quality.c3]', PCT)
rt.row(None, 'Stage-3 ECL Provision (Rs Mn)', '[Asset Quality.p3]*10', '[Asset Quality.p3]*10', NUM)
rt.row(None, 'Credit Cost (% of average AUM)', '[Asset Quality.cc]', '[Asset Quality.cc]', PCT)
rt.gap()
rt.sec('Yields / Costs / Margins')
prior('r_ya', 'Yield on Advances (% , loan interest / average net advances)', f"[PL.il]/{avg('BS.loans')}")
rt.row('r_cof', 'Cost of Funds (%, finance cost ex lease / average borrowings)', '[Segment Profile.cof]', '[Segment Profile.cof]', PCT)
prior(None, 'Spread (%) = Yield on Advances - Cost of Funds', '[r_ya]-[r_cof]')
prior('r_nim', 'NIM (%) = NII / average Interest Earning Assets', f"[PL.nii]/{avg('BS.iea')}")
prior(None, 'NTI / average Total Assets (%)', f"[PL.nti]/{avg('BS.ta')}")
rt.row('r_yld', 'Company basis: Loan interest / average AUM (%)', '[Segment Profile.yld]', '[Segment Profile.yld]', PCT)
rt.row(None, 'Company basis: Spread on AUM (%)', '[r_yld]-[r_cof]', '[r_yld]-[r_cof]', PCT)
rt.row(None, 'Company basis: NII / average AUM (%)', '[PL.nii]/[Disbursement-AUM.avgaum]', '[PL.nii]/[Disbursement-AUM.avgaum]', PCT)
rt.gap()
rt.sec('Other Operating Indicators')
rt.row(None, 'Cost to Net Total Income (%)', '[PL.ci]', '[PL.ci]', PCT)
rt.row(None, 'Opex / average AUM (%)', '[PL.opx]/[Disbursement-AUM.avgaum]', '[PL.opx]/[Disbursement-AUM.avgaum]', PCT)
rt.row(None, 'Interest Income / Total Income (%)', '[PL.int]/[PL.ti]', '[PL.int]/[PL.ti]', PCT)
rt.row(None, 'Non-Interest Income / Net Total Income (%)', '[PL.nonint]/[PL.nti]', '[PL.nonint]/[PL.nti]', PCT)
rt.row(None, 'Debt-Equity Ratio (x)', '[r_bor]/[r_nw]', '[r_bor]/[r_nw]', X)
rt.row(None, 'Leverage (x) = Total Assets / Net Worth', '[r_ta]/[r_nw]', '[r_ta]/[r_nw]', X)
rt.gap()
rt.sec('Capital Adequacy')
rt.row(None, 'CRAR (%)', '[Capital Adequacy.crar]', '[Capital Adequacy.crar]', PCT)
rt.row(None, 'Tier I (%)', '[Capital Adequacy.t1]/[Capital Adequacy.rwa]', '[Capital Adequacy.t1]/[Capital Adequacy.rwa]', PCT)
rt.row(None, 'RWA / Total Assets (x)', '[Capital Adequacy.rwr]', '[Capital Adequacy.rwr]', X)
rt.gap()
rt.sec('Valuation Table')
rt.row(None, 'Net Profit (Rs Mn)', '[r_pat]', '[r_pat]', NUM)
rt.row(None, 'Shares in Issue (Mn, FV Rs 10)', '[PL.shc]*10', '[PL.shc]*10', NUM)
rt.row('r_eps', 'EPS (Rs)', '[PL.eps]', '[PL.eps]', RS)
prior(None, 'EPS Growth (%)', '[r_eps]/[r_eps~]-1')
rt.row('r_pe', 'P/E (x)', '$B$2/[r_eps]', '$B$2/[r_eps]', X)
rt.row('r_bv', 'Book Value per Share (Rs)', '[BS.bvps]', '[BS.bvps]', RS)
rt.row('r_pb', 'P/BV (x)', '$B$2/[r_bv]', '$B$2/[r_bv]', X)
rt.row('r_abv', 'Adj Book Value (Rs/sh) = (Net Worth - Net Stage 3) / Shares', '[BS.abvps]', '[BS.abvps]', RS)
rt.row('r_pabv', 'P/ABV (x)', '$B$2/[r_abv]', '$B$2/[r_abv]', X)
prior('r_roaa', 'ROAA (%) = PAT / average Total Assets', f"[PL.pat]/{avg('BS.ta')}")
prior('r_roae', 'ROAE (%) = PAT / average Net Worth', f"[PL.pat]/{avg('BS.nw')}", first=0.1041)
rt.row('r_dps', 'Dividend Per Share (Rs)', '[PL.dps]', '[PL.dps]', RS)
rt.row(None, 'Dividend Yield (%)', '[r_dps]/$B$2', '[r_dps]/$B$2', PCT)
rt.row(None, 'Market cap at price in B2 (Rs crore, post-issue shares)', '$B$2*[PL.shc@G]', '$B$2*[PL.shc@G]', NUM)
rt.note('Multiples use the price in B2. FY24A-26A use pre-issue book and shares; FY27E onwards include the IPO proceeds.')
rt.gap()
rt.sec('Du Pont Decomposition (% of average Total Assets)')
for k, n, f in [('d_int', 'Yield on Assets (Interest Income)', '[PL.int]'), ('d_fc', 'Less: Cost of Funds (Finance Costs)', '[PL.fc]')]:
    prior(k, n, f"{f}/{avg('BS.ta')}")
prior('d_nim', 'Net Interest Margin', '[d_int]-[d_fc]', bold=True)
for k, n, f in [('d_oth', 'Add: Non-Interest & Other Income', '[PL.nonint]'), ('d_opx', 'Less: Operating Expenses', '[PL.opx]'),
                ('d_imp', 'Less: Impairment / Credit Cost', '[PL.imp]')]:
    prior(k, n, f"{f}/{avg('BS.ta')}")
prior('d_pbt', 'PBT Margin', '[d_nim]+[d_oth]-[d_opx]-[d_imp]', bold=True)
prior('d_tax', 'Less: Tax', f"[PL.tax]/{avg('BS.ta')}")
prior('roa', 'ROAA', '[d_pbt]-[d_tax]', bold=True)
prior('lev', 'Leverage / Equity Multiplier (x)', f"{avg('BS.ta')}/{avg('BS.nw')}", X)
prior('roe', 'ROAE (%) = ROAA x Leverage', '[roa]*[lev]', first=0.1041, bold=True)
rt.note('FY24A RoE is the RHP figure; other FY24A averages need the FY23 balance sheet, which is not in the model. FY25A onwards use opening-closing averages (the RHP uses monthly averages).')

# ------------------------------------------------------------------ IPO valuation
iv.ws.column_dimensions['A'].width = 62
iv.head('Offer', ['Value'])


def one(key, label, val, fmt=NUM, bold=False):
    isf = isinstance(val, str) and '[' in val
    iv.row(key, label, [val], None, fmt, bold, cols=['B'])
    if not isf:
        iv.ws[f'B{iv.k[key]}'].fill = INFILL


one('floor', 'Floor price (Rs)', 123, RS)
one('cap', 'Cap price (Rs)', 130, RS)
one('price', 'Price assumed for share issue (Rs)', 130, RS)
one('fresh', 'Fresh issue (Rs crore)', 750)
one('cost', 'Issue costs borne by company (Rs crore, assumed 4% - not yet disclosed)', 30)
one('newsh', 'New shares (crore)', '[fresh]/[price]', RS)
one('wt', 'Fraction of FY27 the new shares are outstanding', 0.29, RS)
one('ofs', 'Offer for sale (Rs crore, at price)', '5.7234563*[price]')
one('mcap', 'Post-issue market cap at price (Rs crore)', '[price]*[PL.shc@E]', bold=True)
iv.gap()
YH = ['FY26A', 'FY27E', 'FY28E', 'FY29E']
for label, px in [('Multiples at floor Rs 123', 'floor'), ('Multiples at cap Rs 130', 'cap')]:
    iv.head(label, YH)
    for n in ['P/E (post-issue market cap / PAT)', 'P/BV', 'P/ABV']:
        cells = []
        for src in ['D', 'E', 'F', 'G']:
            if n.startswith('P/E'):
                cells.append(f'[{px}@B]*[PL.shc@E]/[PL.pat@{src}]')
            elif src == 'D':  # FY26A pro forma for the issue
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
for m in [1.25, 1.5, 1.75, 2.0, 2.25]:
    r = iv.r
    iv.row(None, f'At {m:.2f}x', [m, '=B%d*%s' % (r, '[BS.abvps@F]'), '=C%d/%s-1' % (r, '[cap@B]')], None, X, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = RS
    iv.ws[f'D{r}'].number_format = PCT
iv.note('A sensitivity only; no target price or recommendation is set in this model.')
iv.gap()
iv.head('Sensitivity of FY28E PAT (+25 bp change)', ['PAT change (Rs cr)', '% of FY28E PAT', 'RoE change'])
for n, sign, base in [('Booked loan yield +25 bp', '', '[Disbursement-AUM.avgaum@F]'), ('Cost of borrowings +25 bp', '-', 'AVERAGE([BS.bor@E],[BS.bor@F])'),
                      ('Credit cost +25 bp', '-', '[Disbursement-AUM.avgaum@F]'), ('Opex ratio +25 bp', '-', '[Disbursement-AUM.avgaum@F]')]:
    r = iv.r
    iv.row(None, n, ['=%s0.0025*%s*(1-[Segment Profile.tax_r@F])' % (sign, base), '=B%d/[PL.pat@F]' % r, '=B%d/AVERAGE([BS.nw@E],[BS.nw@F])' % r], None, NUM, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = PCT
    iv.ws[f'D{r}'].number_format = PCT

# ------------------------------------------------------------------ Half-yearly
HH = ['H1FY26A', 'H2FY26A', 'H1FY27A', 'H2FY27E (implied)']
HC = ['B', 'C', 'D', 'E']
hy.head('Rs crore', HH)


def hrow(key, label, h1p, fyref, h1, h2f, fmt=NUM, bold=False):
    hy.row(key, label, [h1p, fyref, h1, h2f], None, fmt, bold, cols=HC)


data = [('il', 'Interest on loans', 1047.470, 1385.883, '[PL.il@{y}]'),
        ('oin', 'Other income lines', 176.444, 227.107, '([PL.ti@{y}]-[PL.il@{y}])'),
        ('fc', 'Finance costs', 439.496, 573.796, '[PL.fc@{y}]'),
        ('opx', 'Operating expenses', 369.036, 463.693, '[PL.opx@{y}]'),
        ('imp', 'Impairment', 151.797, 145.264, '[PL.imp@{y}]'),
        ('tax', 'Tax', 69.792, 109.737, '[PL.tax@{y}]')]
for k, n, h1p, h1, src in data:
    hrow(k, n, h1p, '%s-[%s@B]' % (src.format(y='D'), k), h1, '%s-[%s@D]' % (src.format(y='E'), k))
for c_key, n, f in [('ppop', 'PPOP', '[il]+[oin]-[fc]-[opx]'), ('pat', 'Profit after tax', '[il]+[oin]-[fc]-[opx]-[imp]-[tax]')]:
    hy.row(c_key, n, [f] * 4, None, NUM, True, cols=HC)
hy.gap()
hrow('dis', 'Disbursements', 4206.524, '[Disbursement-AUM.dis@D]-[dis@B]', 6222.497, '[Disbursement-AUM.dis@E]-[dis@D]')
hrow('aum', 'AUM (closing)', 13802.506, '[Disbursement-AUM.aum@D]', 18099.422, '[Disbursement-AUM.aum@E]')
hrow('avg', 'Average AUM (half-year)', '([Disbursement-AUM.aum@C]+[aum])/2', '([aum~]+[aum])/2', '([aum~]+[aum])/2', '([aum~]+[aum])/2')
for n, f in [('Loan interest / average AUM (annualised)', '2*[il]/[avg]'), ('Opex / average AUM (annualised)', '2*[opx]/[avg]'), ('Credit cost (annualised)', '2*[imp]/[avg]'), ('PAT / average AUM (annualised)', '2*[pat]/[avg]')]:
    hy.row(None, n, [f] * 4, None, PCT, cols=HC)
hy.row(None, 'PAT growth over same half of prior year', [None, None, '[pat]/[pat@B]-1', '[pat]/[pat@C]-1'], None, PCT, cols=HC)
hy.note('H2FY27E is the FY27E forecast less the H1FY27 actual; use it to judge whether the full-year forecast is realistic. Half-year averages are simple, so ratios differ a little from the RHP monthly-average figures.')

# ------------------------------------------------------------------ Executive summary
es.ws.merge_cells('A2:G2')
es.ws['A2'] = 'Built from the RHP dated 2-Dec-2026. FY24A-FY26A are restated actuals; FY27E-FY29E are our estimates. The company gives no guidance in the offer documents.'
es.ws['A2'].font = font(italic=True, color='595959')
es.r = 4
es.sec('1. Snapshot')
for a, b in [('Business', 'Diversified retail lender through InCred Financial Services (NBFC): personal, student, secured business and MSME loans, lending to financial institutions'),
             ('Franchise', '178 branches, 3,429 employees, 55 lenders (Sep-26)'),
             ('AUM', 'Rs 18,099 cr at Sep-26, +31% YoY; personal loans 58%, student loans 18%'),
             ('Asset quality', 'Gross Stage 3 1.93%, net 0.64%, PCR 67% (Sep-26)'),
             ('Capital / rating', 'CRAR 24.0% (all Tier I); CRISIL and ICRA AA- Stable'),
             ('Ownership', 'Promoters Bhupinder Singh and B Singh Holdings; KKR, MNI Ventures and others'),
             ('Offer', 'Rs 123-130; fresh Rs 750 cr + sale of 5.72 cr shares; 9-11 Dec 2026')]:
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
                    ('NIM (on average interest earning assets)', 'Ratios.r_nim', PCT), ('Credit cost', 'Asset Quality.cc', PCT), ('RoA', 'Ratios.roa', PCT), ('RoE', 'Ratios.roe', PCT),
                    ('Gross Stage 3', 'Asset Quality.g3r', PCT), ('CRAR', 'Capital Adequacy.crar', PCT), ('EPS (Rs)', 'PL.eps', RS), ('BVPS (Rs)', 'BS.bvps', RS),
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
