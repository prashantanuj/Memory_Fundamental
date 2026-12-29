# -*- coding: utf-8 -*-
"""
Builds "HUDCO - Financial Model.xlsx"

House pattern (companion Home First / Aadhar / Aavas / Northern Arc models):
Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly,
Asset Quality, Capital Adequacy + the 'Q2FY27 Guidance Map' tab.

Housing & Urban Development Corporation Ltd (NSE HUDCO / BSE 540530) - Govt of India owned (75%)
Navratna NBFC-Infrastructure Finance Company (NBFC-IFC); RBI Upper Layer from Aug-2026.
STANDALONE is the primary basis (Shristi Urban Infrastructure subsidiary is immaterial). FV Rs 10.
Reports in Rs CRORE; every tab is Rs Crore except 'Ratios' (Rs Mn = Rs Cr x 10).

FY23A-FY26A audited (FY22A opening memo in column K) + FY27E-FY30E forecast.
Forecast rebased to H1FY27 actuals and the Q2FY27 earnings-call guidance (6-Nov-2026).
Sources: HUDCO_Financial_Data_Extract.md (this folder).

The script rebuilds the whole workbook on every run; a CMP typed into Ratios!B3 is
carried forward.  Rows are addressed by KEY (not row number): formula templates use
[key] / [key@p] (previous column) / [SHEET!key] and are resolved after layout.
"""
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
OUTFILE = os.path.join(HERE, "HUDCO - Financial Model.xlsx")

EXISTING_CMP = None
try:
    _prev = openpyxl.load_workbook(OUTFILE, data_only=False)
    _v = _prev['Ratios']['B3'].value
    if isinstance(_v, (int, float)):
        EXISTING_CMP = _v
    _prev.close()
except Exception:
    pass

# ---------------------------------------------------------------- styling
NAVY = "1F4E78"
NUM = '#,##0.00;(#,##0.00);"-"'
NUM0 = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
PCT = '0.00%'
XR = '0.00"x"'
FILL_HDR = PatternFill("solid", fgColor=NAVY)
FILL_KEY = PatternFill("solid", fgColor="D9E1F2")


def F(kind, bold=False):
    if kind == 'title':
        return Font(name="Arial", size=14, bold=True, color=NAVY)
    if kind == 'section':
        return Font(name="Arial", size=12, bold=True, color=NAVY)
    if kind == 'hdr':
        return Font(name="Arial", size=10, bold=True, color="FFFFFF")
    if kind == 'input':
        return Font(name="Arial", size=10, bold=bold, color="0000FF")
    if kind == 'check':
        return Font(name="Arial", size=10, bold=True, color="C00000")
    if kind == 'note':
        return Font(name="Arial", size=9, italic=True, color="595959")
    return Font(name="Arial", size=10, bold=bold, color="000000")


H = ['B', 'C', 'D', 'E']                 # FY23A..FY26A
E = ['F', 'G', 'H', 'I']                 # FY27E..FY30E
A = H + E
YA = ['FY23A', 'FY24A', 'FY25A', 'FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
QC = ['B', 'C', 'D', 'E', 'F', 'G']
QL = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'Q2FY27']
ANNUAL_PREV = {'B': 'K', 'C': 'B', 'D': 'C', 'E': 'D', 'F': 'E', 'G': 'F', 'H': 'G', 'I': 'H'}
QTR_PREV = {'C': 'B', 'D': 'C', 'E': 'D', 'F': 'E', 'G': 'F'}

SHEETS = {'ES': 'Executive Summary', 'RT': 'Ratios', 'SP': 'Segment Profile', 'PL': 'PL', 'BS': 'BS',
          'DA': 'Disbursement-AUM', 'QT': 'Quarterly', 'AQ': 'Asset Quality', 'CA': 'Capital Adequacy',
          'GM': 'Q2FY27 Guidance Map'}
ORDER = ['ES', 'RT', 'SP', 'PL', 'BS', 'DA', 'QT', 'AQ', 'CA', 'GM']

wb = openpyxl.Workbook()
wb.remove(wb.active)
TOKEN = re.compile(r'\[(?:([A-Z]{2})!)?([a-z][a-z0-9_]*)(?:@([pA-K]))?\]')
REG = {}


def cr(v):
    """Rs million -> Rs crore."""
    if v is None:
        return None
    if isinstance(v, (list, tuple)):
        return [cr(x) for x in v]
    return round(v / 10.0, 4)


def pc(v):
    """percent number -> fraction."""
    if v is None:
        return None
    if isinstance(v, (list, tuple)):
        return [pc(x) for x in v]
    return round(v / 100.0, 8)


class Sheet:
    def __init__(self, code, title, width_a=72, col_w=13):
        self.code = code
        self.ws = wb.create_sheet(SHEETS[code])
        self.ws.sheet_view.showGridLines = False
        self.ws.column_dimensions['A'].width = width_a
        self.ws['A1'] = title
        self.ws['A1'].font = F('title')
        self.r = 2
        self.rows = {}
        self.pending = []
        self.col_w = col_w
        REG[code] = self

    # -- layout helpers
    def header(self, labels=YA, cols=A, k=None, row=None, first=None):
        r = row or self.r
        for c, lab in list(zip(cols, labels)) + ([('K', k)] if k else []):
            x = self.ws[f'{c}{r}']
            x.value = lab
            x.font = F('hdr')
            x.fill = FILL_HDR
            x.alignment = Alignment(horizontal='center')
            self.ws.column_dimensions[c].width = self.col_w
        if first:
            self.ws[f'A{r}'] = first
            self.ws[f'A{r}'].font = F('hdr')
            self.ws[f'A{r}'].fill = FILL_HDR
        if row is None:
            self.r += 1

    def section(self, text, years=False, k=None):
        self.r += 1
        self.ws[f'A{self.r}'] = text
        self.ws[f'A{self.r}'].font = F('section')
        if years:
            self.header(row=self.r, k=k)
        self.r += 1

    def note(self, text, height=None):
        r = self.r
        self.ws[f'A{r}'] = text
        self.ws[f'A{r}'].font = F('note')
        self.ws[f'A{r}'].alignment = Alignment(wrap_text=True, vertical='top')
        self.ws.merge_cells(f'A{r}:I{r}')
        self.ws.row_dimensions[r].height = height or max(26, 13 * (len(text) // 165 + 1))
        self.r += 1

    def row(self, key, label, h=None, k=None, e=None, f=None, hf=None, fmt=NUM, bold=False, shade=False,
            kf=None):
        """h: 4 hist values | k: FY22A memo value | e: FY27E-30E list (inputs) or template str |
        f: template for B..I | hf: template for B..E | kf: template for K."""
        r = self.r
        self.r += 1
        if key:
            assert key not in self.rows, (self.code, key)
            self.rows[key] = r
        self.ws[f'A{r}'] = label
        self.ws[f'A{r}'].font = F('x', bold)
        spec = {}
        if f is not None:
            for c in A:
                spec[c] = f
        if hf is not None:
            for c in H:
                spec[c] = hf
        if h is not None:
            for c, v in zip(H, h):
                if v is not None:
                    spec[c] = v
        if e is not None:
            if isinstance(e, str):
                for c in E:
                    spec[c] = e
            else:
                for c, v in zip(E, e):
                    if v is not None:
                        spec[c] = v
        if k is not None:
            spec['K'] = k
        if kf is not None:
            spec['K'] = kf
        for c, v in spec.items():
            self.pending.append((r, c, v, fmt, bold))
        if shade:
            for c in ['A'] + list(spec.keys()):
                self.ws[f'{c}{r}'].fill = FILL_KEY
        return r

    def addr(self, key, col):
        return f'{col}{self.rows[key]}'

    def resolve(self, prevmap):
        for r, c, v, fmt, bold in self.pending:
            cell = self.ws[f'{c}{r}']
            if isinstance(v, str) and v.startswith('='):
                def sub(m, c=c):
                    sh, key, col = m.group(1), m.group(2), m.group(3)
                    tgt = REG[sh] if sh else self
                    if col is None:
                        cc = c
                    elif col == 'p':
                        cc = prevmap.get(c)
                        if cc is None:
                            raise ValueError(f'no previous column: {self.code} {v} at {c}')
                    else:
                        cc = col
                    a = f'{cc}{tgt.rows[key]}'
                    if sh and sh != self.code:
                        return f"'{SHEETS[sh]}'!{a}"
                    return a
                inp = not TOKEN.search(v)          # pure hard-code arithmetic => input
                cell.value = TOKEN.sub(sub, v)
                cell.font = F('input' if inp else 'x', bold)
            else:
                cell.value = v
                cell.font = F('input', bold)
            cell.number_format = fmt


def G(key):
    return f'=IFERROR([{key}]/[{key}@p]-1,"n/m")'


###############################################################################
# PL
###############################################################################
pl = Sheet('PL', 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
pl.r = 2
pl.note('Audited standalone Ind-AS, Rs crore. FY25A/FY26A from AR2026; FY23A/FY24A from AR2024; FY22A memo (col K, used for '
        'averages/growth) from AR2023. The net fair-value result is shown within non-interest income (the statutory statement '
        'shows it in expenses): FY26A is a Rs 955 Cr derivative / FX-hedge loss on the forex-swap borrowings plus a Rs 19 Cr '
        'investment gain. Revenue and expense lines are hard-coded audited figures; subtotals are formulas and tie to the '
        'reported PBT / PAT (memo rows).')
pl.header(k='FY22A memo')

pl.section('1. Interest Income & Expense')
pl.row('int_loan', 'Interest income on loans (net of EIR adjustments)', h=[6957.03, 7618.95, 10149.21, 12969.88], k=6870.30,
       e='=[SP!m_int]')
pl.row('int_oth', 'Interest on investments & bank deposits', h=[26.41, 34.26, 51.12, 126.37], k=17.75, e='=[SP!m_oi]')
pl.row('int_tot', 'Total interest income', f='=[int_loan]+[int_oth]', kf='=[int_loan]+[int_oth]', bold=True)
pl.row('int_g', 'Interest income growth (%, YoY)', f=G('int_tot'), fmt=PCT)
pl.row('fc', 'Finance costs', h=[4507.08, 4960.82, 6747.45, 8930.69], k=4532.53, e='=[SP!m_fc]')
pl.row('fc_g', 'Finance costs growth (%, YoY)', f=G('fc'), fmt=PCT)
pl.row('nii', 'Net Interest Income (NII = total interest income - finance costs)', f='=[int_tot]-[fc]',
       kf='=[int_tot]-[fc]', bold=True, shade=True)
pl.row('nii_g', 'NII growth (%, YoY)', f=G('nii'), fmt=PCT)

pl.section('2. Non-Interest & Other Income')
pl.row('div_inc', 'Dividend income', h=[0.06, 5.89, 7.38, 8.09], k=0.08, e=[9.0, 9.0, 9.0, 9.0])
pl.row('rent', 'Rental income (owned office space)', h=[54.18, 54.76, 56.29, 44.94], k=49.04, e=[28.0, 28.0, 28.0, 28.0])
pl.row('fee_inc', 'Fees & commission income', h=[2.66, 0.64, 0, 0], k=2.57, e=[2.0, 2.0, 2.0, 2.0])
pl.row('fv', 'Net gain / (loss) on fair-value changes (derivatives & investments)', h=[7.46, 68.69, 45.92, -936.63], k=12.31,
       e=[0.0, 0.0, 0.0, 0.0])
pl.row('sos', 'Sale of services', h=[1.66, 1.10, 1.37, 1.12], k=2.03, e=[1.5, 1.5, 1.5, 1.5])
pl.row('oi', 'Other income (incl. interest on income-tax refunds)', h=[36.72, 163.81, 37.09, 176.73], k=43.58,
       e=[50.0, 40.0, 40.0, 40.0])
pl.row('nonint', 'Total non-interest & other income', f='=[div_inc]+[rent]+[fee_inc]+[fv]+[sos]+[oi]',
       kf='=[div_inc]+[rent]+[fee_inc]+[fv]+[sos]+[oi]', bold=True)
pl.row('nonint_g', 'Non-interest income growth (%, YoY)', f=G('nonint'), fmt=PCT)
pl.row('totinc', 'Memo: Total income (interest + non-interest)', f='=[int_tot]+[nonint]', kf='=[int_tot]+[nonint]')
pl.row('nonint_x', 'Memo: non-interest income excl. net fair-value result', f='=[nonint]-[fv]', kf='=[nonint]-[fv]')

pl.r += 1
pl.row('nti', 'Net Total Income (NTI = NII + non-interest income)', f='=[nii]+[nonint]', kf='=[nii]+[nonint]',
       bold=True, shade=True)
pl.row('nti_g', 'NTI growth (%, YoY)', f=G('nti'), fmt=PCT)

pl.section('3. Operating Expenses')
pl.row('emp', 'Employee benefit expenses', h=[186.62, 232.51, 230.04, 268.08], k=218.09, e='=[emp@p]*(1+[g_emp])')
pl.row('dep', 'Depreciation & amortisation', h=[11.31, 9.86, 10.64, 12.53], k=7.90, e='=[dep@p]*(1+[g_dep])')
pl.row('csr', 'Corporate social responsibility expenses', h=[44.98, 45.57, 49.27, 57.89], k=46.95, e='=[a_csr]*[pbt@p]')
pl.row('oe', 'Other expenses', h=[118.34, 60.87, 82.16, 88.15], k=89.67, e='=[oe@p]*(1+[g_oe])')
pl.row('fee_exp', 'Fee & commission expense', h=[2.13, 3.12, 2.66, 3.32], k=2.24, e=[5.0, 5.0, 5.0, 5.0])
pl.row('opex', 'Total operating expenditure', f='=[emp]+[dep]+[csr]+[oe]+[fee_exp]',
       kf='=[emp]+[dep]+[csr]+[oe]+[fee_exp]', bold=True)
pl.row('opex_g', 'Opex growth (%, YoY)', f=G('opex'), fmt=PCT)
pl.row('cti', 'Cost to Net Total Income (%)', f='=[opex]/[nti]', fmt=PCT)
pl.row('opa', 'Opex / average total assets (%)', f='=[opex]/AVERAGE([BS!ta@p],[BS!ta])', fmt=PCT)

pl.r += 1
pl.row('ppop', 'Pre-Provisioning Operating Profit (PPOP)', f='=[nti]-[opex]', kf='=[nti]-[opex]', bold=True, shade=True)
pl.row('ppop_x', 'Memo: PPOP excl. net fair-value result', f='=[ppop]-[fv]', kf='=[ppop]-[fv]')
pl.row('ppop_g', 'PPOP growth (%, YoY)', f=G('ppop'), fmt=PCT)
pl.row('imp', 'Impairment on financial instruments (negative = net ECL reversal)', h=[-73.69, -208.09, -410.50, -191.60],
       k=-245.66, e='=[a_cc]*AVERAGE([AQ!gross@p],[AQ!gross])')
pl.row('cc', 'Credit cost / average gross loan principal (%)', f='=[imp]/AVERAGE([AQ!gross@p],[AQ!gross])', fmt=PCT)
pl.row('cca', 'Credit cost / average total assets (%)', f='=[imp]/AVERAGE([BS!ta@p],[BS!ta])', fmt=PCT)

pl.r += 1
pl.row('pbt', 'Profit Before Tax', f='=[ppop]-[imp]', kf='=[ppop]-[imp]', bold=True, shade=True)
pl.row('pbt_rep', 'Memo: PBT as reported (audited)', h=[2289.41, 2843.44, 3636.66, 3221.44], k=2345.94)
pl.row('pbt_g', 'PBT growth (%, YoY)', f=G('pbt'), fmt=PCT)

pl.section('Tax')
pl.row('tax_c', 'Current tax', h=[435.00, 510.50, 637.00, 603.00], k=419.00, e='=(1-[a_defsh])*[a_etr]*[pbt]')
pl.row('tax_d', 'Deferred tax charge / (credit)', h=[154.19, 215.68, 292.90, -1459.07], k=210.58, e='=[a_defsh]*[a_etr]*[pbt]')
pl.row('tax_p', 'Tax pertaining to earlier years', h=[-1.40, 0.52, -2.38, 43.14], k=-0.24, e=[0, 0, 0, 0])
pl.row('tax', 'Total tax expense', f='=[tax_c]+[tax_d]+[tax_p]', kf='=[tax_c]+[tax_d]+[tax_p]', bold=True)
pl.row('etr', 'Effective tax rate (%)', f='=[tax]/[pbt]', fmt=PCT)
pl.r += 1
pl.row('pat', 'Profit After Tax (PAT)', f='=[pbt]-[tax]', kf='=[pbt]-[tax]', bold=True, shade=True)
pl.row('pat_rep', 'Memo: PAT as reported (audited)', h=[1701.62, 2116.74, 2709.14, 4034.37], k=1716.60)
pl.row('pat_g', 'PAT growth (%, YoY)', f=G('pat'), fmt=PCT)
pl.row('pat_n', 'Memo: PAT at a normalised 21% tax rate (strips the FY26A deferred-tax credit)', f='=[pbt]*(1-0.21)', kf='=[pbt]*(1-0.21)')
pl.row('oci', 'Other comprehensive income (net of tax)', h=[24.74, 19.78, -164.80, -557.22], k=-1.92, e=[0, 0, 0, 0])
pl.row('tci', 'Total comprehensive income', f='=[pat]+[oci]', kf='=[pat]+[oci]', bold=True)

pl.section('Dividend & Perpetual-Bond Coupon')
pl.row('dps', 'Dividend per share declared for the year (Rs, FV Rs 10)', h=[3.85, 4.15, 4.15, 6.05], k=3.50,
       e='=[a_payout]*[pat]/[shares]')
pl.row('div', 'Dividend declared for the year (Rs Cr)', f='=[dps]*[shares]', kf='=[dps]*[shares]')
pl.row('div_paid', 'Dividend paid in the year (Rs Cr; cash - derived TCI less change in other equity for FY23A-25A)',
       h=[749.43, 967.47, 1188.85, 910.86], e='=[a_dpr]*[div@p]+(1-[a_dpr])*[div]')
pl.row('payout', 'Payout ratio (%, declared / PAT)', f='=[div]/[pat]', kf='=[div]/[pat]', fmt=PCT)
pl.row('perp', 'Perpetual-bond coupon charged to equity (post-tax, Rs Cr)', h=[0, 0, 0, 0], e=[85.0, 90.0, 90.0, 90.0])

pl.section('Per-Share Data')
pl.row('shares', 'Period-end shares outstanding (Cr, FV Rs 10)', f='=[BS!shares]', kf='=[BS!shares]', fmt=NUM)
pl.row('eps', 'EPS (Rs) - reported (A) / (PAT - perpetual coupon) / shares (E)', hf='=[eps_rep]', kf='=[eps_rep]',
       e='=([pat]-[perp])/[shares]', bold=True, shade=True)
pl.row('eps_rep', 'EPS as reported - basic (Rs)', h=[8.50, 10.57, 13.53, 20.15], k=8.57)
pl.row('eps_pe', 'Memo: PAT / period-end shares (all years)', f='=[pat]/[shares]', kf='=[pat]/[shares]')

pl.section('Assumptions - P&L Drivers (FY27E-30E)', years=True)
pl.row('g_emp', 'Employee cost growth (%)', h=['=[emp]/[emp@p]-1'] * 4, e=pc([6, 8, 8, 8]), fmt=PCT)
pl.row('g_dep', 'Depreciation growth (%)', h=['=[dep]/[dep@p]-1'] * 4, e=pc([-10, 5, 5, 5]), fmt=PCT)
pl.row('a_csr', 'CSR spend, % of prior-year PBT (statutory 2% of average profits)', h=['=[csr]/[pbt@p]'] * 4,
       e=pc([2.0, 2.0, 2.0, 2.0]), fmt=PCT)
pl.row('g_oe', 'Other expenses growth (%)', h=['=[oe]/[oe@p]-1'] * 4, e=pc([19, 10, 10, 10]), fmt=PCT)
pl.row('a_cc', 'Credit cost, % of average gross loan principal (negative = net reversal)', h=['=[cc]'] * 4,
       e=pc([-0.055, -0.02, 0.03, 0.04]), fmt=PCT)
pl.row('a_etr', 'Effective tax rate (%)', h=['=[etr]'] * 4, e=pc([21.0, 21.0, 21.0, 21.0]), fmt=PCT)
pl.row('a_defsh', 'Deferred tax, % of total tax', h=['=[tax_d]/[tax]'] * 4, e=pc([7.0, 7.0, 7.0, 7.0]), fmt=PCT)
pl.row('a_payout', 'Dividend payout (%, of PAT; DIPAM floor = higher of 30% of PAT or 5% of net worth)',
       h=['=[payout]'] * 4, e=pc([31.0, 31.0, 31.0, 31.0]), fmt=PCT)
pl.row('a_dpr', 'Share of cash dividend paid in the year that belongs to the PRIOR year (final dividend)',
       h=[None, None, None, None], e=pc([21.0, 21.0, 21.0, 21.0]), fmt=PCT)
pl.note('Basis for FY27E-30E (Q2FY27 call, 6-Nov-2026, plus H1FY27 actuals - PAT Rs 1,762 Cr, +31.5% YoY): loan yield and cost '
        'of funds are built on the Segment Profile tab; "zero FX translation loss going forward" (fair-value line held at nil); '
        'credit cost negative for the next 1-2 years (PCR ~95%), turning to a small charge as the stock of reversible ECL is '
        'exhausted; tax ~21% (new regime plus special-reserve deduction); payout at the DIPAM floor. The Board decided on '
        '12-Dec-2025 not to withdraw from the Special Reserve u/s 36(1)(viii), so no deferred-tax liability is created - '
        'this gave a net deferred-tax credit of Rs 1,459 Cr in FY26A (Rs 1,530 Cr in Q4FY26) and distorts FY26A PAT and RoE (see memo row). OCI is held at nil.')

###############################################################################
# BS
###############################################################################
bs = Sheet('BS', 'BALANCE SHEET - STANDALONE (Rs Cr)')
bs.note('Audited standalone Ind-AS, Rs crore. FY25A/FY26A from AR2026; FY24A and restated FY23A from AR2024; FY22A opening '
        '(col K) from AR2023. Every historical column ties to reported Total Assets. FY27E-30E: "Cash & bank balances" is the '
        'balancing item, CHECK row = 0.00. The Rs 1,442 Cr perpetual bonds (Q4FY26) are Ind-AS equity ("instruments entirely '
        'equity in nature") and sit inside net worth.')
bs.header(k='FY22A memo')
bs.section('Liabilities & Equity')
bs.row('esc', 'Equity share capital (FV Rs 10)', h=[2001.90] * 4, k=2001.90, e='=[shares]*[fv_ps]')
bs.row('perp', 'Instruments entirely equity in nature (perpetual bonds)', h=[0, 0, 0, 1442.00], k=0, e='=[perp@p]')
bs.row('oth_eq', 'Other equity', h=[13443.35, 14612.40, 15967.89, 18533.30], k=12466.42,
       e='=[oth_eq@p]+[PL!pat]+[PL!oci]-[PL!div_paid]-[PL!perp]')
bs.row('nw', 'Net worth (incl. perpetual bonds)', f='=[esc]+[perp]+[oth_eq]', kf='=[esc]+[perp]+[oth_eq]', bold=True, shade=True)
bs.row('debt', 'Debt securities (taxable, tax-free & GoI fully-serviced bonds)', h=[48192.09, 42146.27, 55907.15, 60814.71],
       k=54450.18, e='=[a_ds]*[borr_tot]')
bs.row('borr', 'Borrowings other than debt securities (bank, FCNR(B), ECB/ODA, refinance, CP)',
       h=[14711.28, 31849.59, 51389.61, 80862.29], k=7048.96, e='=[borr_tot]-[debt]')
bs.row('borr_tot', 'Total borrowings', hf='=[debt]+[borr]', kf='=[debt]+[borr]', e='=[a_lev]*[loans]', bold=True)
bs.row('ofl', 'Other financial liabilities (derivative liabilities, payables, deposits, other)',
       h=[1213.40, 1135.99, 1341.22, 2663.97], k=1657.45, e='=[a_ofl]*[loans]')
bs.row('prov', 'Provisions, current-tax & other non-financial liabilities', h=[402.82, 449.48, 423.69, 521.61], k=426.65,
       e='=[a_prov]*[loans]')
bs.row('dtl', 'Deferred tax liabilities (nil from FY26A - special-reserve DTL reversed)', h=[1006.12, 1228.45, 1465.93, 0],
       k=843.61, e='=[dtl@p]')
bs.row('tl', 'Total Liabilities & Equity', f='=[nw]+[borr_tot]+[ofl]+[prov]+[dtl]', kf='=[nw]+[borr_tot]+[ofl]+[prov]+[dtl]',
       bold=True, shade=True)

bs.section('Assets')
bs.row('loans', 'Loans (net of ECL allowance; incl. accrued interest & staff loans)', h=[79236.97, 91365.05, 124340.71, 160547.15],
       k=76989.92, e='=[DA!net]')
bs.row('inv', 'Investments', h=[631.37, 298.81, 1319.62, 2228.66], k=258.71, e='=[a_inv]*[borr_tot]')
bs.row('deriv', 'Derivative financial assets (FX-swap / hedge MTM)', h=[0.02, 305.89, 1643.28, 2154.88], k=0.32,
       e='=[a_der]*[loans]')
bs.row('fa', 'Fixed assets (investment property, PPE, CWIP, intangibles, held for sale)', h=[109.36, 103.25, 103.93, 111.04],
       k=118.52, e='=[fa@p]*(1+[a_fag])')
bs.row('oth_a', 'Other assets (receivables, other financial & non-financial, tax assets / DTA)',
       h=[924.39, 963.72, 1025.31, 1571.95], k=883.77, e='=[a_otha]*[loans]')
bs.row('cash', 'Cash, cash equivalents & bank balances (balancing item)', h=[68.85, 387.36, 64.54, 226.11], k=643.93,
       e='=[tl]-[loans]-[inv]-[deriv]-[fa]-[oth_a]')
bs.row('ta', 'Total Assets', f='=[loans]+[inv]+[deriv]+[fa]+[oth_a]+[cash]', kf='=[loans]+[inv]+[deriv]+[fa]+[oth_a]+[cash]',
       bold=True, shade=True)
bs.r += 1
bs.row('ta_rep', 'Memo: reported Total Assets (audited)', h=[80970.96, 93424.08, 128497.39, 166839.79], k=78895.17)
bs.row('chk', 'CHECK: Total Assets - Total Liabilities & Equity (must = 0)', f='=ROUND([ta]-[tl],1)', kf='=ROUND([ta]-[tl],1)')
bs.row('chk_rep', 'CHECK: model Total Assets - reported (historical, rounding only)', hf='=ROUND([ta]-[ta_rep],2)',
       kf='=ROUND([ta]-[ta_rep],2)')

bs.section('Per-share inputs')
bs.row('shares', 'Period-end shares outstanding (Cr)', hf='=[esc]/$B${fv}', kf='=[esc]/$B${fv}', e='=[shares@p]')
bs.row('bvps', 'Book value per share incl. perpetual bonds (Rs) - company basis', f='=[nw]/[shares]', kf='=[nw]/[shares]')
bs.row('bvps_x', 'Book value per share excl. perpetual bonds (Rs)', f='=([nw]-[perp])/[shares]', kf='=([nw]-[perp])/[shares]')

bs.section('Assumptions - Balance Sheet Drivers (FY27E-30E)', years=True)
bs.row('a_lev', 'Total borrowings / net loans (x)', h=['=[borr_tot]/[loans]'] * 4, e=[0.895, 0.900, 0.900, 0.900], fmt=XR)
bs.row('a_ds', 'Debt securities, % of total borrowings', h=['=[debt]/[borr_tot]'] * 4, e=pc([34.5, 31.0, 28.0, 26.0]), fmt=PCT)
bs.row('a_ofl', 'Other financial liabilities, % of net loans', h=['=[ofl]/[loans]'] * 4, e=pc([2.6, 2.2, 2.0, 2.0]), fmt=PCT)
bs.row('a_prov', 'Provisions & other liabilities, % of net loans', h=['=[prov]/[loans]'] * 4, e=pc([0.33, 0.32, 0.31, 0.30]), fmt=PCT)
bs.row('a_inv', 'Investments, % of total borrowings', h=['=[inv]/[borr_tot]'] * 4, e=pc([1.3, 1.3, 1.3, 1.3]), fmt=PCT)
bs.row('a_der', 'Derivative assets, % of net loans', h=['=[deriv]/[loans]'] * 4, e=pc([2.1, 2.0, 1.8, 1.6]), fmt=PCT)
bs.row('a_fag', 'Fixed assets growth (%)', h=['=[fa]/[fa@p]-1'] * 4, e=pc([8, 8, 8, 8]), fmt=PCT)
bs.row('a_otha', 'Other assets, % of net loans', h=['=[oth_a]/[loans]'] * 4, e=pc([0.95, 0.95, 0.95, 0.95]), fmt=PCT)
fv_row = bs.row('fv_ps', 'Face value per share (Rs)', h=[10, 10, 10, 10], k=10, e=[10, 10, 10, 10], fmt=NUM0)
bs.pending = [(r, c, (v.replace('{fv}', str(fv_row)) if isinstance(v, str) else v), fm, b) for r, c, v, fm, b in bs.pending]
bs.note('Borrowings / net loans: 0.88x at Mar-26 and Sep-26. Cash is the plug and is deliberately small (HUDCO runs Rs 65-390 Cr of '
        'balances plus liquid undrawn bank lines); a_lev is set so the plug stays positive and in line. Debt securities hold '
        'flat in rupees (bond yields ~8% vs bank / ECB at 6.5-7.25%), so the debt-security share falls as the book grows. '
        'Derivative assets and other financial liabilities jumped in H1FY27 with the RBI forex-swap window borrowings '
        '(Sep-26: derivative assets Rs 4,630 Cr, other financial liabilities Rs 6,101 Cr) and normalise from FY28E. No equity '
        'raise is modelled; no further perpetual issue is modelled.')

###############################################################################
# Disbursement-AUM
###############################################################################
da = Sheet('DA', 'LOAN BOOK BUILD, SANCTIONS, DISBURSEMENTS & FRANCHISE (Rs Cr)')
da.note('Loan portfolio = gross loan principal outstanding (sum of the Ind-AS stage tables) and includes the Rs 20,000 Cr "EBR" '
        'loan to BMTPC (funded by GoI fully-serviced bonds; ~40 bp spread; guided to run off by FY2028-29). The model grows the '
        'book EX-EBR; disbursements are the OUTPUT (net growth plus run-off), cross-checked to the Rs 65,000 Cr FY27 internal '
        'target. Net loans on the balance sheet = principal + accrued interest / staff-loan adjustment - ECL.')
da.header(k='FY22A memo')
da.section('1. Loan Book Build')
da.row('exebr_g', 'Loan book growth ex-EBR (%, YoY)', hf='=[exebr]/[exebr@p]-1', e=pc([27.9, 20.0, 18.0, 15.0]), fmt=PCT)
da.row('exebr', 'Loan principal ex-EBR', hf='=[port]-[ebr]', kf='=[port]-[ebr]', e='=[exebr@p]*(1+[exebr_g])')
da.row('ebr', 'EBR loan to BMTPC (GoI fully-serviced bond funded; held at Rs 20,000 Cr since FY19)', h=[20000] * 4, k=20000,
       e=[20000, 10000, 0, 0])
da.row('port', 'Gross loan principal outstanding', hf='=[AQ!gross]', kf='=[AQ!gross]', e='=[exebr]+[ebr]', bold=True, shade=True)
da.row('port_g', 'Loan book growth (%, YoY)', f='=[port]/[port@p]-1', fmt=PCT)
da.row('avg_port', 'Average gross loan principal', f='=AVERAGE([port@p],[port])')
da.row('adj_pct', 'Accrued interest / staff-loan adjustment, % of principal', hf='=[adj]/[port]', kf='=[adj]/[port]',
       e=pc([0.90, 0.90, 0.90, 0.90]), fmt=PCT)
da.row('adj', 'Adjustment: BS net loans + ECL - principal', hf='=[BS!loans]+[AQ!ecl_tot]-[port]',
       kf='=[BS!loans]+[AQ!ecl_tot]-[port]', e='=[adj_pct]*[port]')
da.row('ecl_pct', 'ECL allowance, % of principal', f='=[AQ!ecl_tot]/[port]', kf='=[AQ!ecl_tot]/[port]', fmt=PCT)
da.row('net', 'Net loans (feeds BS)', hf='=[BS!loans]', kf='=[BS!loans]', e='=[port]+[adj]-[AQ!ecl_tot]', bold=True, shade=True)
da.row('net_g', 'Net loan growth (%, YoY)', f='=[net]/[net@p]-1', fmt=PCT)

da.section('2. Sanctions, Disbursements & Run-off', years=True, k='FY22A memo')
da.row('sanc', 'Loan sanctions (Rs Cr)', h=[24572, 82387, 127952, 164758], e='=[sanc@p]*(1+[sanc_g])', fmt=NUM0)
da.row('sanc_g', 'Sanctions growth (%, YoY)', hf='=IFERROR([sanc]/[sanc@p]-1,"n/m")', e=pc([21.0, 15.0, 12.0, 10.0]), fmt=PCT)
da.row('disb', 'Disbursements (Rs Cr)', h=[8466, 17987, 40038, 51194],
       e='=([exebr]-[exebr@p])+[runoff]*[exebr@p]', fmt=NUM0, bold=True)
da.row('disb_g', 'Disbursement growth (%, YoY)', f='=IFERROR([disb]/[disb@p]-1,"n/m")', fmt=PCT)
da.row('disb_sanc', 'Disbursements / sanctions in the year (%)', f='=[disb]/[sanc]', fmt=PCT)
da.row('runoff', 'Implied run-off (repayments, prepayments, write-offs), % of opening ex-EBR principal',
       hf='=([disb]-[exebr]+[exebr@p])/[exebr@p]', e=pc([17.5, 18.0, 18.0, 18.0]), fmt=PCT)
da.row('ui', 'Memo: Urban Infrastructure loans (Rs Cr)', h=[36982, 49143, 76333, 118673])
da.row('ah', 'Memo: Affordable Housing loans (Rs Cr)', h=[43761, 43511, 48495, 42051])
da.row('ui_p', 'Urban Infrastructure share of principal (%)', hf='=[ui]/([ui]+[ah])', fmt=PCT)

da.section('3. Franchise & Productivity', years=True, k='FY22A memo')
da.row('emp', 'Employees (nos.)', h=[673, 621, 619, 585], e=[595, 605, 615, 625], fmt=NUM0)
da.row('port_emp', 'Loan principal per employee (Rs Cr)', hf='=[port]/[emp]', e='=[port]/[emp]')
da.row('pat_emp', 'PAT per employee (Rs Cr)', f='=[PL!pat]/[emp]')
da.row('opex_emp', 'Operating expenses per employee (Rs Cr)', f='=[PL!opex]/[emp]')
da.note('Guidance (Q2FY27 call, 6-Nov-2026): loan book ~Rs 2 lakh Cr by Mar-27 and Rs 3 lakh Cr by 2030; FY27 internal '
        'disbursement target Rs 65,000 Cr (H1: Rs 35,372 Cr, +37% YoY); sanctions ~Rs 1 lakh Cr per half-year (H1FY27: Rs 104,592 '
        'Cr) with a Rs 3-4 lakh Cr pipeline. The book was Rs 186,111 Cr at Sep-26 (+28.7% YoY, +15.8% HoH), so FY27E ex-EBR '
        'growth of 27.9% implies a slower H2 (+8%). Run-off at 17.5% in FY27E produces disbursements of ~Rs 64,000 Cr against the '
        '65,000 target. Organisation: 20 regional and 8 development offices; 613 employees at Sep-26.')

###############################################################################
# Segment Profile
###############################################################################
sp = Sheet('SP', 'PRODUCT, YIELD & FUNDING PROFILE (ONE Ind AS 108 segment - financing of housing & urban infrastructure)')
sp.note('HUDCO reports a single operating segment. In place of a segment P&L this tab carries the loan-book mix (Urban '
        'Infrastructure vs Affordable Housing; Government vs private borrowers), the live loan-yield build (drives PL interest '
        'income) and the two-instrument cost-of-funds build (drives PL finance costs), plus the borrowing profile.')
sp.header(k='FY22A memo')
sp.section('1. Loan Book Mix (principal, Rs Cr)')
sp.row('ui', 'Urban Infrastructure', hf='=[DA!ui]', fmt=NUM0)
sp.row('ah', 'Affordable Housing', hf='=[DA!ah]', fmt=NUM0)
sp.row('ui_p', 'Urban Infrastructure share (%)', hf='=[ui]/([ui]+[ah])', fmt=PCT)
sp.row('govt', 'Government / agency borrowers (state govts, parastatals, ULBs)', h=[78267, 90342, 122920, 158957], fmt=NUM0)
sp.row('pvt', 'Private borrowers', h=[2476, 2312, 1908, 1767], fmt=NUM0)
sp.row('govt_p', 'Government share (%)', hf='=[govt]/([govt]+[pvt])', fmt=PCT)
sp.r += 1
sp.header(['Mar-26', 'Jun-26', 'Sep-26'], ['B', 'C', 'D'])
for key, lab, vals in [('s_ui', 'Urban Infrastructure (Rs Cr)', [118673, 129333, 141681]),
                       ('s_ah', 'Affordable Housing (Rs Cr)', [42051, 43790, 44430])]:
    r = sp.row(key, lab)
    for c, v in zip(['B', 'C', 'D'], vals):
        sp.pending.append((r, c, v, NUM0, False))
r = sp.row('s_govt', 'Government borrowers (Rs Cr; Sep-25 / Mar-26 / Sep-26)')
for c, v in zip(['B', 'C', 'D'], [142685, 158957, 184715]):
    sp.pending.append((r, c, v, NUM0, False))
r = sp.row('s_pvt', 'Private borrowers (Rs Cr; Sep-25 / Mar-26 / Sep-26)')
for c, v in zip(['B', 'C', 'D'], [1869, 1767, 1396]):
    sp.pending.append((r, c, v, NUM0, False))
sp.note('Government rows in the snapshot table are Sep-25 / Mar-26 / Sep-26 (not Mar / Jun / Sep). Urban Infrastructure now '
        'drives growth: share of principal rose from 46% (FY23A) to 74% (FY26A) and ~76% at Sep-26. Private-sector exposure is '
        'under 1% of the book.')

sp.section('2. Yield Build - LIVE DRIVER for PL interest income (FY27E-30E)', years=True, k='FY22A memo')
sp.row('avg_port', 'Average gross loan principal', f='=AVERAGE([DA!port@p],[DA!port])')
sp.row('yld', 'Yield on average loan principal (%) - implied (A) / input (E)', hf='=[PL!int_loan]/[avg_port]',
       e=pc([8.95, 9.05, 9.10, 9.10]), fmt=PCT, bold=True)
sp.row('m_int', 'Model interest income on loans (Rs Cr)', f='=[yld]*[avg_port]', bold=True)
sp.row('treas_base', 'Treasury base: opening cash, bank balances & investments', f='=[BS!cash@p]+[BS!inv@p]')
sp.row('treas_y', 'Yield on treasury base (%)', hf='=[PL!int_oth]/[treas_base]', e=pc([6.5, 6.5, 6.5, 6.5]), fmt=PCT)
sp.row('m_oi', 'Model interest on investments & deposits (Rs Cr)', f='=[treas_y]*[treas_base]')
sp.row('chk_int', 'Check: model interest income - PL (must = 0)', f='=ROUND([m_int]+[m_oi]-[PL!int_tot],1)')
sp.note('Treasury income is struck on the OPENING treasury balance so the balance-sheet cash plug does not create a circular '
        'reference. Loan yield 8.95% in FY27E (Q1FY27 8.9%, Q2FY27 9.0% on average principal; company-basis H1FY27 8.83% incl. EBR '
        'vs 9.13% FY26): management raised the MCLR by 15 bp, ~Rs 20,000 Cr of loans reset in H1 and the policy is moving to '
        'quarterly reset. FY28E +15 bp for the reset pass-through and the run-off of the low-yield EBR loan.')

sp.section('3. Cost of Funds Build - LIVE DRIVER for PL finance costs (FY27E-30E)', years=True, k='FY22A memo')
sp.row('b_ds', 'Debt securities - period end', f='=[BS!debt]', kf='=[BS!debt]')
sp.row('b_b', 'Borrowings other than debt securities - period end', f='=[BS!borr]', kf='=[BS!borr]')
sp.row('b_tot', 'Total borrowings (book value)', f='=[b_ds]+[b_b]', kf='=[b_ds]+[b_b]', bold=True)
sp.row('r_ds', 'Cost of debt securities (%)', hf='=[i_ds]/AVERAGE([b_ds@p],[b_ds])', e=pc([8.00, 8.00, 8.00, 8.00]), fmt=PCT)
sp.row('r_b', 'Cost of other borrowings (%)', hf='=[i_b]/AVERAGE([b_b@p],[b_b])', e=pc([6.60, 6.80, 6.90, 6.90]), fmt=PCT)
sp.row('i_ds', 'Interest on debt securities (Rs Cr)', h=[3793.42, 3549.55, 3692.48, 4703.30], k=4346.43,
       e='=[r_ds]*AVERAGE([b_ds@p],[b_ds])')
sp.row('i_b', 'Interest on borrowings (Rs Cr)', h=[709.52, 1408.85, 3051.57, 4224.78], k=184.59,
       e='=[r_b]*AVERAGE([b_b@p],[b_b])')
sp.row('i_o', 'Other interest / finance cost (Rs Cr)', hf='=[PL!fc]-[i_ds]-[i_b]', kf='=[PL!fc]-[i_ds]-[i_b]', e=[3.0, 3.0, 3.0, 3.0])
sp.row('m_fc', 'Model finance costs (Rs Cr)', f='=[i_ds]+[i_b]+[i_o]', bold=True)
sp.row('cof', 'Blended cost of borrowings (%, finance cost / average book borrowings)', f='=[m_fc]/AVERAGE([b_tot@p],[b_tot])',
       fmt=PCT, bold=True)
sp.row('spread_m', 'Model spread: loan yield - cost of borrowings (%)', f='=[yld]-[cof]', fmt=PCT, bold=True, shade=True)
sp.note('Company cost of funds 7.44% (FY25), 7.17% (FY26), 7.07% (H1FY27), incl. EBR; fresh borrowings were raised at 6.75% '
        '(FY25), 6.56% (FY26) and 6.62% (H1FY27: Rs 35,470 Cr incl. Rs 14,973 Cr of foreign-currency loans through the RBI '
        'concessional forex-swap window; $2 bn raised at ~6.5-6.75%, >$3 bn targeted by 31-Dec). Bond yields at ~8% keep '
        'management out of the bond market in H2; bank loans ~7.25%. Debt-security cost is anchored at ~8.0% (GoI 8.47%, tax-free '
        '8.04%, taxable ~7.1-7.3%). Management guides spread ~2% and NIM >=3% ex-EBR.')

sp.section('4. Company-Disclosed Operating Parameters (reference; incl. / excl. EBR)')
sp.header(['FY25', 'FY26', 'H1FY26', 'H1FY27'], ['B', 'C', 'D', 'E'])
for key, lab, vals in [
    ('co_yi', 'Yield on loan - incl. EBR', [9.50, 9.13, 9.12, 8.83]), ('co_yx', 'Yield on loan - excl. EBR', [9.65, 9.18, 9.17, 8.82]),
    ('co_ci', 'Cost of funds - incl. EBR', [7.44, 7.17, 7.04, 7.07]), ('co_cx', 'Cost of funds - excl. EBR', [7.15, 6.93, None, 6.86]),
    ('co_si', 'Spread - incl. EBR', [2.06, 1.96, 2.08, 1.76]), ('co_sx', 'Spread - excl. EBR', [2.49, 2.25, None, 1.96]),
    ('co_ni', 'NIM - incl. EBR', [3.22, 2.91, 2.98, 2.64]), ('co_nx', 'NIM - excl. EBR', [3.86, 3.31, None, 2.93]),
    ('co_roa', 'Return on assets', [2.44, 2.73, None, 1.95]), ('co_roe', 'Return on equity', [15.08, 18.36, None, 15.35])]:
    r = sp.row(key, lab)
    for c, v in zip(['B', 'C', 'D', 'E'], pc(vals)):
        if v is not None:
            sp.pending.append((r, c, v, PCT, False))
sp.note('FY26 RoE of 18.36% is flattered by the Rs 1,459 Cr net deferred-tax credit. H1FY27 spread / NIM are lower than FY26 because the '
        'forex-swap borrowings are priced into cost of funds ahead of the loan reset.')

sp.section('5. Borrowing Profile (principal outstanding, Rs Cr)')
sp.header(['Mar-24', 'Mar-25', 'Mar-26', 'Sep-26'], ['B', 'C', 'D', 'E'])
bor = [('bp_goi', 'GoI fully-serviced bonds', [20000, 20000, 20000, 20000]),
       ('bp_tf', 'Tax-free bonds', [12372.38, 12372.38, 10684.70, 10684.70]),
       ('bp_tx', 'Taxable bonds (incl. capital-gain bonds)', [9810.00, 23578.50, 30174.63, 29019.57]),
       ('bp_st', 'Bank loans - short term', [6654.56, 4555.68, 2503.72, 3881.92]),
       ('bp_mt', 'Bank loans - mid term (Mar-25 incl. FCNR(B) Rs 15,563 Cr)', [19756.55, 39418.12, 59967.51, 67150.99]),
       ('bp_fc', 'FCNR(B) - shown separately in Mar-24 only', [3990.18, 0, 0, 0]),
       ('bp_ecb', 'ECB / ODA', [894.03, 7063.59, 12475.64, 29088.53]),
       ('bp_ref', 'Refinance (NHB / other FI)', [554.52, 292.33, 5583.41, 4550.95])]
first = None
for key, lab, vals in bor:
    r = sp.row(key, lab)
    first = first or r
    for c, v in zip(['B', 'C', 'D', 'E'], vals):
        sp.pending.append((r, c, v, NUM, False))
r = sp.row('bp_fcb', 'Memo: FCNR(B) included within mid-term bank loans', fmt=NUM)
for c, v in zip(['B', 'C', 'D', 'E'], [0, 15563.34, 0, 0]):
    sp.pending.append((r, c, v, NUM, False))
sp.row('bp_tot', 'Total borrowings (principal)', hf='=[bp_goi]+[bp_tf]+[bp_tx]+[bp_st]+[bp_mt]+[bp_fc]+[bp_ecb]+[bp_ref]',
       bold=True, shade=True)
sp.row('bp_fx', 'ECB / ODA share, %', hf='=[bp_ecb]/[bp_tot]', fmt=PCT)
sp.row('bp_fix', 'Bonds (GoI + tax-free + taxable) share, %', hf='=([bp_goi]+[bp_tf]+[bp_tx])/[bp_tot]', fmt=PCT)
sp.note('Principal totals differ from balance-sheet carrying values (amortised cost, EIR, accrued interest, FX translation). '
        'External-commercial and FCNR(B) borrowings are fully hedged (cost of hedging shows in finance cost and the net '
        'fair-value line). Sep-25 total Rs 126,035 Cr, Dec-25 Rs 136,415 Cr, Jun-25 Rs 116,429 Cr (Quarterly tab).')

###############################################################################
# Asset Quality
###############################################################################
aq = Sheet('AQ', 'ASSET QUALITY & PROVISIONING (Rs Cr)')
aq.note('Stage-wise gross carrying amount (principal) and ECL from the AR loan notes. Stage 3 = GNPA. HUDCO is ~99% '
        'Government / agency exposure, so credit cost has been a net REVERSAL for four years as legacy private-sector NPAs are '
        'resolved (NCLT / DRT). FY27E-30E: GNPA %, Stage-3 PCR and Stage 1+2 cover are inputs.')
aq.header(k='FY22A memo')
aq.section('1. GNPA / NNPA / Coverage')
aq.row('gross', 'Gross loan principal', hf='=[s1g]+[s2g]+[s3g]', kf='=[s1g]+[s2g]+[s3g]', e='=[DA!port]')
aq.row('gnpa_p', 'Gross Stage 3 / GNPA (%, of gross principal)', hf='=[gnpa]/[gross]', kf='=[gnpa]/[gross]',
       e=pc([0.55, 0.45, 0.40, 0.40]), fmt=PCT, bold=True, shade=True)
aq.row('gnpa', 'Gross Stage 3 / GNPA (Rs Cr)', hf='=[s3g]', kf='=[s3g]', e='=[gnpa_p]*[gross]')
aq.row('pcr', 'Stage-3 provision coverage (Stage-3 ECL / Gross Stage 3)', hf='=[ecl3]/[gnpa]', kf='=[ecl3]/[gnpa]',
       e=pc([94.0, 94.0, 94.0, 94.0]), fmt=PCT)
aq.row('ecl3', 'Stage-3 ECL (Rs Cr)', hf='=[s3p]', kf='=[s3p]', e='=[pcr]*[gnpa]')
aq.row('nnpa', 'Net Stage 3 / NNPA (Rs Cr)', f='=[gnpa]-[ecl3]', kf='=[gnpa]-[ecl3]')
aq.row('nnpa_p', 'NNPA (%, of net loans)', f='=[nnpa]/[BS!loans]', kf='=[nnpa]/[BS!loans]', fmt=PCT, bold=True)
aq.row('s12c', 'Stage 1+2 ECL cover (% of Stage 1+2 principal)', hf='=[ecl12]/([s1g]+[s2g])', kf='=[ecl12]/([s1g]+[s2g])',
       e=pc([0.025, 0.025, 0.025, 0.025]), fmt='0.000%')
aq.row('ecl12', 'Stage 1+2 ECL (Rs Cr)', hf='=[s1p]+[s2p]', kf='=[s1p]+[s2p]', e='=[s12c]*([gross]-[gnpa])')
aq.row('ecl_tot', 'Total ECL allowance on loans (Rs Cr)', f='=[ecl3]+[ecl12]', kf='=[ecl3]+[ecl12]', bold=True)
aq.row('ecl_cov', 'Total ECL / gross principal (%)', f='=[ecl_tot]/[gross]', kf='=[ecl_tot]/[gross]', fmt=PCT)
aq.row('nnpa_nw', 'Net Stage 3 / Net worth (%)', f='=[nnpa]/[BS!nw]', fmt=PCT)

aq.section('2. Credit Cost', years=True, k='FY22A memo')
aq.row('cc_amt', 'Impairment charge / (reversal) in P&L', f='=[PL!imp]', kf='=[PL!imp]')
aq.row('wo', 'Implied write-offs / other ECL movements (opening ECL + P&L charge - closing ECL)',
       f='=[ecl_tot@p]+[PL!imp]-[ecl_tot]')
aq.row('cc_l', 'Credit cost / average gross principal (%)', f='=[PL!cc]', fmt=PCT)
aq.row('cc_a', 'Credit cost / average total assets (%)', f='=[PL!cca]', fmt=PCT)

aq.section('3. Ind-AS Stage 1 / 2 / 3 (principal and ECL, Rs Cr)', years=True, k='FY22A memo')
aq.row('s1g', 'Stage 1 - principal', h=[72929.89, 86063.16, 110884.96, 145126.33], k=73516.18)
aq.row('s2g', 'Stage 2 - principal', h=[5054.26, 4078.51, 11852.49, 13924.13], k=2187.60)
aq.row('s3g', 'Stage 3 - principal', h=[2759.17, 2513.00, 2090.65, 1673.84], k=2809.20)
aq.row('s1p', 'Stage 1 - ECL', h=[29.43, 28.33, 18.36, 24.03], k=30.84)
aq.row('s2p', 'Stage 2 - ECL', h=[46.69, 8.70, 6.55, 8.70], k=51.36)
aq.row('s3p', 'Stage 3 - ECL', h=[2351.91, 2183.04, 1786.29, 1588.48], k=2421.41)
aq.row('s1c', 'Stage 1 coverage (%)', hf='=[s1p]/[s1g]', kf='=[s1p]/[s1g]', fmt='0.000%')
aq.row('s2c', 'Stage 2 coverage (%)', hf='=[s2p]/[s2g]', kf='=[s2p]/[s2g]', fmt='0.000%')
aq.row('s2s', 'Stage 2 share of gross principal (%)', hf='=[s2g]/[gross]', kf='=[s2g]/[gross]', fmt=PCT)
aq.row('chk_net', 'Check: principal + adjustment - ECL - balance-sheet net loans (must = 0 in history)',
       hf='=ROUND([DA!port]+[DA!adj]-[ecl_tot]-[BS!loans],1)', kf='=ROUND([DA!port]+[DA!adj]-[ecl_tot]-[BS!loans],1)')
aq.note('Stage 2 jumped to Rs 11,852 Cr at Mar-25 (9.5% of the book) on a large government-agency exposure that is serviced but '
        'past the SICR threshold; it stays ~8.7% at Mar-26 with negligible ECL (government counterparties, PD close to nil). '
        'GNPA fell from 2.71% (FY24A) to 1.04% (FY26A) and 0.71% at Sep-26 (Rs 1,314 Cr; net Rs 82 Cr, 0.04%); remaining GNPA is '
        'mostly under NCLT / DRT. Management targets zero net NPA and expects negative credit cost for 1-2 more years; the '
        '"implied write-off" row shows the ECL release not routed through P&L (write-offs and stage-3 resolutions). Modelled '
        'credit cost reverts to a small charge from FY29E.')

###############################################################################
# Capital Adequacy
###############################################################################
ca = Sheet('CA', 'CAPITAL ADEQUACY - RBI NBFC-IFC DIRECTIONS (Rs Cr)')
ca.note('Tier I, Tier II and risk-weighted assets are disclosed in rupee terms in the AR capital-adequacy note (FY22A as '
        'reported in AR2023; FY23A as restated in AR2024). FY27E-30E: Tier I = net worth x Tier I / net worth ratio (the '
        'perpetual bonds count as Tier I); RWA = total assets x risk density. Regulatory minimum CRAR is 15% (Tier I 10%).')
ca.header(k='FY22A memo')
ca.section('1. Capital Base')
ca.row('t1', 'Tier I capital', h=[14647.09, 15490.79, 16833.48, 21090.84], k=13890.64, e='=[t1_nw]*[BS!nw]', bold=True)
ca.row('t1_nw', 'Tier I / accounting net worth (x)', hf='=[t1]/[BS!nw]', kf='=[t1]/[BS!nw]', e=[0.96, 0.96, 0.96, 0.96], fmt=XR)
ca.row('t2', 'Tier II capital', h=[30.95, 30.82, 18.43, 32.72], k=31.47, e='=[t2@p]')
ca.row('tc', 'Total capital', f='=[t1]+[t2]', kf='=[t1]+[t2]', bold=True)
ca.section('2. Risk-Weighted Assets', years=True, k='FY22A memo')
ca.row('ta', 'Total assets', f='=[BS!ta]', kf='=[BS!ta]')
ca.row('dens', 'Risk density: RWA / total assets (%)', hf='=[rwa]/[ta]', kf='=[rwa]/[ta]', e=pc([36.0, 37.0, 37.5, 38.0]), fmt=PCT)
ca.row('rwa', 'Risk-weighted assets', h=[20021.39, 26925.41, 36164.66, 52899.87], k=18739.83, e='=[dens]*[ta]', bold=True)
ca.row('rwa_g', 'RWA growth (%)', f='=[rwa]/[rwa@p]-1', fmt=PCT)
ca.section('3. Ratios', years=True, k='FY22A memo')
ca.row('t1r', 'Tier I (%)', f='=[t1]/[rwa]', kf='=[t1]/[rwa]', fmt=PCT)
ca.row('t2r', 'Tier II (%)', f='=[t2]/[rwa]', kf='=[t2]/[rwa]', fmt=PCT)
ca.row('crar', 'CRAR - total capital adequacy (%)', f='=[t1r]+[t2r]', kf='=[t1r]+[t2r]', fmt=PCT, bold=True, shade=True)
ca.row('crar_rep', 'CRAR as reported', h=pc([73.31, 57.65, 46.60, 39.93]), k=pc(74.29), fmt=PCT)
ca.row('crar_min', 'Regulatory minimum CRAR', f='=0.15', fmt=PCT)
ca.row('lev', 'Leverage: total assets / net worth (x)', f='=[ta]/[BS!nw]', kf='=[ta]/[BS!nw]', fmt=XR)
ca.row('de', 'Debt / equity (x)', f='=[BS!borr_tot]/[BS!nw]', kf='=[BS!borr_tot]/[BS!nw]', fmt=XR)
ca.note('FY22A is the figure re-stated as the comparative in AR2023 (74.29%); AR2022 had printed 64.65% on provisional, unaudited accounts. CRAR fell from 74% (FY22A) to 39.9% (FY26A) and 32.55% at Sep-26 (CET1 30.12%) as the book tripled with no capital '
        'raise; risk density rose with the shift to Urban Infrastructure and the large Stage-2 government exposure. The '
        'Rs 1,442 Cr perpetual bonds (Q4FY26) added ~270 bp. Government shareholding is 75% (MoHUA now holds all of it); '
        'DIPAM requires a dividend of at least 30% of PAT or 5% of net worth. No capital raise is modelled: CRAR stays above '
        '25% through FY30E. RBI moved HUDCO to the NBFC Upper Layer in Aug-2026.')

###############################################################################
# Quarterly (formula-driven, Rs Cr; inputs typed in Rs Cr)
###############################################################################
qt = Sheet('QT', 'QUARTERLY TREND - Q1FY26 to Q2FY27 (Rs Cr)', width_a=64, col_w=12)
QX = ['H', 'I', 'J', 'K', 'L']
qt.ws['A2'] = ('Statutory standalone P&L from the quarterly results filings (limited-review); balance sheet at Sep-25, Mar-26 and '
               'Sep-26 only (half-yearly disclosure); volumes, ratios and borrowings from the investor presentations. Blue = typed '
               'input; black = formula. n.d. = not disclosed.')
qt.ws['A2'].font = F('note')
qt.r = 3
qt.header(QL + ['QoQ', 'YoY', 'H1FY26', 'H1FY27', 'H1 YoY'], QC + QX, first='Rs Cr unless stated')
qt.ws.freeze_panes = 'B4'
QFLOW = []


def qin(key, label, vals, mn=False, fmt=NUM, bold=False, shade=False, change=None, h1=None):
    r = qt.row(key, label, fmt=fmt, bold=bold, shade=shade)
    for c, v in zip(QC, vals):
        if v is None:
            qt.ws[f'{c}{r}'] = 'n.d.'
            qt.ws[f'{c}{r}'].font = F('note')
            qt.ws[f'{c}{r}'].alignment = Alignment(horizontal='right')
            continue
        qt.pending.append((r, c, v, fmt, bold))
    QFLOW.append((r, change, h1, fmt, bold, shade, [v is not None for v in vals]))
    return r


def qf(key, label, tmpl, fmt=NUM, bold=False, shade=False, change=None, h1=None, cols=QC):
    r = qt.row(key, label, fmt=fmt, bold=bold, shade=shade)
    for c in cols:
        qt.pending.append((r, c, tmpl, fmt, bold))
    QFLOW.append((r, change, h1, fmt, bold, shade, [c in cols for c in QC]))
    return r


def qsec(t):
    qt.section(t)


qsec('1. Profit & Loss - same layout as the PL tab (NII, other income, opex, PPOP, credit cost, PBT, PAT)')
qin('int_inc', 'Total interest income (loans, investments & deposits)', [2924.64, 3197.32, 3418.90, 3555.39, 3709.57, 4023.09], bold=True, change='g', h1='sum')
qin('fc', 'Finance costs', [1976.31, 2146.94, 2394.15, 2413.29, 2560.73, 2856.58], change='g', h1='sum')
qf('nii', 'Net Interest Income (NII)', '=[int_inc]-[fc]', bold=True, shade=True, change='g', h1='sum')
qin('div', '  Dividend income', [0, 8.09, 0, 0, 0, 8.90], h1='sum')
qin('rent', '  Rental income', [12.67, 12.94, 12.20, 7.13, 7.07, 7.11], change='g', h1='sum')
qin('fee', '  Fees & commission income', [0, 0, 0, 0, 0, 0.90], h1='sum')
qin('fv', '  Net gain / (loss) on fair-value changes (derivatives & investments)', [-111.21, -65.57, -293.45, -466.40, 0.02, 0.05], h1='sum')
qin('sos', '  Sale of services', [0, 0.68, 0.10, 0.34, 0.51, 0.37], h1='sum')
qin('oi', '  Other income', [8.16, 31.99, 74.37, 62.21, 20.32, 10.97], change='g', h1='sum')
qf('nonint', 'Total other (non-interest) income', '=[div]+[rent]+[fee]+[fv]+[sos]+[oi]', bold=True, change='g', h1='sum')
qf('nonint_x', 'Other income excl. net fair-value result', '=[nonint]-[fv]', change='g', h1='sum')
qf('nti', 'Net Total Income (NII + other income)', '=[nii]+[nonint]', bold=True, shade=True, change='g', h1='sum')
qin('emp', '  Employee benefit expenses', [68.32, 66.05, 73.91, 59.80, 71.24, 62.82], change='g', h1='sum')
qin('dep', '  Depreciation & amortisation', [2.94, 2.81, 3.00, 3.78, 1.99, 3.00], h1='sum')
qin('csr', '  CSR expenses', [14.39, 14.50, 14.50, 14.50, 15.95, 15.97], h1='sum')
qin('oe', '  Other expenses', [16.07, 17.32, 15.36, 39.40, 20.86, 32.22], change='g', h1='sum')
qin('fee_exp', '  Fee & commission expense', [1.95, 0.11, 0.42, 0.84, 0.46, 2.52], h1='sum')
qf('opex', 'Total operating expenses', '=[emp]+[dep]+[csr]+[oe]+[fee_exp]', bold=True, change='g', h1='sum')
qf('ppop', 'Pre-Provisioning Operating Profit (PPOP)', '=[nti]-[opex]', bold=True, shade=True, change='g', h1='sum')
qf('core_ppop', 'Core PPOP (ex net fair-value result)', '=[ppop]-[fv]', change='g', h1='sum')
qin('imp', 'Impairment on financial instruments (negative = reversal)', [-102.95, -16.99, -77.71, 6.05, 0.06, -44.18], h1='sum')
qf('pbt', 'Profit Before Tax', '=[ppop]-[imp]', bold=True, shade=True, change='g', h1='sum')
qin('pbt_rep', 'PBT as reported', [857.23, 954.71, 788.49, 621.01, 1066.20, 1122.46], h1='sum')
qf('chk_pbt', 'CHECK: computed PBT - reported', '=ROUND([pbt]-[pbt_rep],2)', h1='sum')
qin('tax_c', '  Current tax (incl. earlier years)', [140.57, 184.19, 151.36, 170.02, 205.78, 190.31], h1='sum')
qin('tax_d', '  Deferred tax', [86.43, 60.69, -75.87, -1530.32, 9.31, 21.11], h1='sum')
qf('tax', 'Total tax expense', '=[tax_c]+[tax_d]', change='g', h1='sum')
qf('pat', 'Profit After Tax (PAT)', '=[pbt]-[tax]', bold=True, shade=True, change='g', h1='sum')
qin('pat_rep', 'PAT as reported', [630.23, 709.83, 713.00, 1981.31, 851.11, 911.04], h1='sum')
qf('chk_pat', 'CHECK: computed PAT - reported', '=ROUND([pat]-[pat_rep],2)', h1='sum')
qf('pat_n', 'Memo: PAT at a normalised 21% tax rate', '=[pbt]*(1-0.21)', change='g', h1='sum')
qin('eps', 'EPS - basic (Rs, not annualised)', [3.15, 3.55, 3.56, 9.90, 4.25, 4.55], fmt=NUM, change='g', h1='sum')
qf('ti', 'Memo: total income (interest + other income)', '=[int_inc]+[nonint]', change='g', h1='sum')

qsec('2. Mix of Earnings (computed)')
qf('oi_nti', 'Other income / net total income', '=[nonint]/[nti]', fmt=PCT, change='bp')
qf('fv_pbt', 'Net fair-value result / PBT', '=[fv]/[pbt]', fmt=PCT, change='bp')
qf('imp_pbt', 'Credit reversal / PBT', '=-[imp]/[pbt]', fmt=PCT, change='bp')

qsec('3. Margins & Efficiency (computed)')
qf('cti', 'Cost to income (opex / NTI)', '=[opex]/[nti]', fmt=PCT, change='bp')
qf('etr', 'Effective tax rate', '=[tax]/[pbt]', fmt=PCT, change='bp')
qf('pat_m', 'PAT / total interest income', '=[pat]/[int_inc]', fmt=PCT, change='bp')
qf('yl', 'Interest income / average loan portfolio (annualised)', '=[int_inc]*4/AVERAGE([port@p],[port])', fmt=PCT, change='bp', cols=QC[1:])
qf('cb', 'Finance cost / average principal borrowings (annualised)', '=[fc]*4/AVERAGE([bt@p],[bt])', fmt=PCT, change='bp', cols=['C', 'D', 'E'])
qf('sprd', 'Computed spread', '=[yl]-[cb]', fmt=PCT, change='bp', cols=['C', 'D', 'E'])
qf('nim', 'NII / average loan portfolio (annualised)', '=[nii]*4/AVERAGE([port@p],[port])', fmt=PCT, change='bp', cols=QC[1:])
qf('opa', 'Opex / average loan portfolio (annualised)', '=[opex]*4/AVERAGE([port@p],[port])', fmt=PCT, change='bp', cols=QC[1:])
qf('roe', 'RoE (annualised, computed on average net worth)', '=[pat]*4/AVERAGE([nw@p],[nw])', fmt=PCT, bold=True, change='bp', cols=QC[1:])
qf('roe_n', 'RoE at a normalised 21% tax rate', '=[pbt]*(1-0.21)*4/AVERAGE([nw@p],[nw])', fmt=PCT, bold=True, change='bp', cols=QC[1:])

qsec('4. Company-Reported Asset-Quality, Leverage & Capital Ratios')
for key, lab, vals in [
    ('r_gnpa', 'Gross NPA (%)', [1.34, 1.21, 1.08, 1.04, 0.96, 0.71]),
    ('r_nnpa', 'Net NPA (%)', [0.09, 0.07, 0.06, 0.05, 0.05, 0.04]),
    ('r_pcr', 'Provision coverage on Stage 3 (%)', [93.49, 94.55, 94.70, 94.90, 95.06, 93.76]),
    ('r_crar', 'CRAR (%)', [41.72, 38.03, 38.28, 39.93, 39.41, 32.55])]:
    qin(key, lab, pc(vals), fmt=PCT, change='bp', h1='last', bold=key == 'r_crar')
qin('r_cet', 'CET1 (%)', [None, None, None, None, None, pc(30.12)], fmt=PCT)
qin('r_de', 'Debt / equity (x)', [6.61, 6.98, 7.28, 6.43, 6.70, 7.16], fmt=XR, h1='last')
qin('bvps', 'Book value per share incl. perpetual bonds (Rs)', [None, None, None, 109.78, None, 114.69], fmt=NUM)
qin('nw', 'Net worth (incl. perpetual bonds)', [17655.92, 18037.03, 18744.90, 21977.20, 22867.28, 22959.05], bold=True, change='g', h1='last')

qsec('5. Gross NPA & Provisions (Rs Cr)')
qin('gnpa', 'Gross NPA', [None, None, None, 1673.84, 1668.86, 1314.31], bold=True)
qin('nnpa', 'Net NPA', [None, None, None, 85.36, 82.43, 82.04])
qin('ecl', 'Total ECL allowance on loans', [1702.89, 1680.17, 1615.44, 1621.29, 1621.00, 1278.95], change='g', h1='last')
qf('ecl_p', 'Total ECL / loan portfolio', '=[ecl]/[port]', fmt=PCT, change='bp', h1='last')

qsec('6. Balance Sheet (half-yearly disclosure)')
BSQ = ['C', 'E', 'G']
for key, lab, vals in [
    ('cash', 'Cash & bank balances', [None, 156.55, None, 226.11, None, 185.90]),
    ('der_a', 'Derivative financial assets', [None, 2053.49, None, 2154.88, None, 4629.83]),
    ('recv', 'Receivables', [None, 4.90, None, 7.35, None, 5.06]),
    ('loans', 'Loans (net)', [None, 144209.48, None, 160547.15, None, 186502.06]),
    ('inv', 'Investments', [None, 1702.62, None, 2228.66, None, 2094.72]),
    ('ofa', 'Other financial assets', [None, 686.49, None, 894.63, None, 751.68]),
    ('onfa', 'Non-financial assets', [None, 452.48, None, 781.01, None, 867.59])]:
    qin(key, lab, vals, change='g' if key == 'loans' else None, h1='last', bold=key == 'loans')
qin('ta', 'Total assets (reported)', [None, 149266.01, None, 166839.79, None, 195036.84], bold=True, shade=True, change='g', h1='last')
qf('chk_a', 'CHECK: sum of asset lines - total assets', '=ROUND([cash]+[der_a]+[recv]+[loans]+[inv]+[ofa]+[onfa]-[ta],1)', cols=BSQ)
for key, lab, vals in [
    ('der_l', 'Derivative financial liabilities', [None, 448.93, None, 235.01, None, 253.07]),
    ('pay', 'Payables', [None, 11.91, None, 10.62, None, 12.02]),
    ('ds', 'Debt securities', [None, 61847.62, None, 60814.71, None, 59654.36]),
    ('bo', 'Borrowings other than debt securities', [None, 64989.96, None, 80862.29, None, 105505.10]),
    ('ofl', 'Other financial liabilities', [None, 2022.60, None, 2418.34, None, 6100.71]),
    ('ctl', 'Current tax liability', [None, 0.11, None, 0, None, 9.83]),
    ('prov', 'Provisions', [None, 433.56, None, 397.00, None, 412.39]),
    ('dtl', 'Deferred tax liabilities', [None, 1333.62, None, 0, None, 0]),
    ('onfl', 'Other non-financial liabilities', [None, 140.67, None, 124.61, None, 130.31])]:
    qin(key, lab, vals, h1='last', change='g' if key in ('ds', 'bo') else None)
qf('tle', 'Total liabilities & equity (liabilities above + net worth)',
   '=[der_l]+[pay]+[ds]+[bo]+[ofl]+[ctl]+[prov]+[dtl]+[onfl]+[nw]', bold=True, shade=True, cols=BSQ)
qf('chk_bs', 'CHECK: total assets - total liabilities & equity (rounding)', '=ROUND([ta]-[tle],1)', cols=BSQ)
qf('bt_bv', 'Book borrowings (debt securities + other borrowings)', '=[ds]+[bo]', change='g', h1='last', cols=BSQ)
qf('lev', 'Leverage: total assets / net worth (x)', '=[ta]/[nw]', fmt=XR, cols=BSQ)

qsec('7. Business Volumes & Borrowings')
qin('sanc', 'Loan sanctions', [34224, 58761, 46167, 25606, 65485, 39107], bold=True, change='g', h1='sum')
qin('disb', 'Disbursements', [12812, 13026, 15509, 9847, 16377, 18995], bold=True, change='g', h1='sum')
qin('port', 'Loan portfolio outstanding (principal, incl. EBR)', [134410, 144554, 155631, 160724, 173123, 186111], bold=True, shade=True, change='g', h1='last')
qf('disb_p', 'Disbursements / opening portfolio (annualised)', '=[disb]*4/[port@p]', fmt=PCT, change='bp', cols=QC[1:])
qf('runoff', 'Implied run-off, % of opening portfolio (annualised)', '=([port@p]+[disb]-[port])*4/[port@p]', fmt=PCT, change='bp', cols=QC[1:])
qin('bt', 'Total borrowings - principal (incl. GoI bonds)', [116429.41, 126035.46, 136415.40, 141389.61, None, 164376.66], bold=True, change='g', h1='last')
qf('bt_port', 'Borrowings (principal) / loan portfolio', '=[bt]/[port]', fmt=PCT, cols=['B', 'C', 'D', 'E', 'G'])
qin('r_cof', 'Average cost of borrowings on the stock (company, %)', [pc(7.11), None, None, None, None, None], fmt=PCT)
qt.note('Q1FY26 average cost of borrowings 7.11% (all borrowings, incl. GoI bonds at 8.47%) per the Jun-25 presentation; stock-level '
        'cost for later quarters is not given in text form. H1FY27 gross raising Rs 35,470 Cr at 6.62% (Rs 14,973 Cr via the forex-swap '
        'window). Q4FY26 net fair-value result (-Rs 466 Cr) and Q3FY26 (-Rs 293 Cr) are the FX-swap derivative losses; '
        'Q4FY26 PAT of Rs 1,981 Cr includes a Rs 1,530 Cr deferred-tax credit (special-reserve DTL not withdrawn). Q1/Q2FY27 net '
        'fair-value result is nil. "Current tax" includes tax of earlier years (FY26: Rs 43 Cr, Q-split not given). The '
        'borrowing total at Jun-26 is not in text form in the presentation.')

# QoQ / YoY / H1 columns
for r, change, h1, fmt, bold, shade, have in QFLOW:
    def put(col, formula, nf):
        c = qt.ws[f'{col}{r}']
        c.value = formula
        c.font = F('x', bold)
        c.number_format = nf
        if shade:
            c.fill = FILL_KEY
    if change == 'g':
        if have[5] and have[4]:
            put('H', f'=IFERROR(G{r}/F{r}-1,"n/m")', PCT)
        if have[5] and have[1]:
            put('I', f'=IFERROR(G{r}/C{r}-1,"n/m")', PCT)
    elif change == 'bp':
        if have[5] and have[4]:
            put('H', f'=ROUND((G{r}-F{r})*10000,0)', '#,##0" bp";-#,##0" bp";"0 bp"')
        if have[5] and have[1]:
            put('I', f'=ROUND((G{r}-C{r})*10000,0)', '#,##0" bp";-#,##0" bp";"0 bp"')
    if h1 == 'sum' and fmt != PCT:
        put('J', f'=B{r}+C{r}', fmt)
        put('K', f'=F{r}+G{r}', fmt)
        if change == 'g':
            put('L', f'=IFERROR(K{r}/J{r}-1,"n/m")', PCT)
    elif h1 == 'last' and have[1] and have[5]:
        put('J', f'=C{r}', fmt)
        put('K', f'=G{r}', fmt)
        if change == 'g':
            put('L', f'=IFERROR(K{r}/J{r}-1,"n/m")', PCT)
        elif change == 'bp':
            put('L', f'=ROUND((K{r}-J{r})*10000,0)', '#,##0" bp";-#,##0" bp";"0 bp"')
qt.ws.column_dimensions['H'].width = 11
qt.ws.column_dimensions['I'].width = 11

###############################################################################
# Ratios (Rs Mn)
###############################################################################
rt = Sheet('RT', 'HUDCO - RATIO ANALYSIS (STANDALONE)')
rt.ws['A3'] = 'CMP (Rs)'
rt.ws['A3'].font = F('x', True)
rt.ws['B3'] = EXISTING_CMP if EXISTING_CMP is not None else 166.58
rt.ws['B3'].font = F('input', True)
rt.ws['B3'].number_format = NUM
rt.ws['C3'] = '<- manual: NSE close 30-Sep-2026 (Rs 166.58); update with a live quote'
rt.ws['C3'].font = F('note')
rt.ws['A4'] = 'Absolute Rs figures on this tab only are in Rs MILLION (= Rs Crore x 10); every other tab is Rs Crore.'
rt.ws['A4'].font = F('note')
rt.r = 5


def rtsec(t):
    rt.section(t, years=True, k='FY22A memo')


def mn(key, label, src, bold=False, kk=True):
    rt.row(key, label, f=f'=[{src}]*10', kf=(f'=[{src}]*10' if kk else None), bold=bold)


rtsec('Profit & Loss Account (Rs Mn)')
mn('int', 'Interest income', 'PL!int_tot')
mn('fc', 'Finance costs', 'PL!fc')
mn('nii', 'Net interest income', 'PL!nii', True)
mn('nonint', 'Non-interest & other income (incl. net fair-value result)', 'PL!nonint')
mn('nti', 'Net total income', 'PL!nti', True)
mn('opex', 'Total operating expenditure', 'PL!opex')
mn('ppop', 'Pre-provisioning operating profit', 'PL!ppop', True)
mn('imp', 'Impairment (negative = reversal)', 'PL!imp')
mn('pbt', 'Profit before tax', 'PL!pbt')
mn('tax', 'Tax', 'PL!tax')
mn('pat', 'Profit after tax', 'PL!pat', True)

rtsec('Balance Sheet (Rs Mn)')
mn('esc', 'Equity capital', 'BS!esc')
mn('perp', 'Perpetual bonds (equity in nature)', 'BS!perp')
mn('oeq', 'Other equity', 'BS!oth_eq')
mn('nw', 'Net worth', 'BS!nw', True)
mn('borr', 'Total borrowings', 'BS!borr_tot')
rt.row('othl', 'Other liabilities, provisions & DTL', f='=([BS!ofl]+[BS!prov]+[BS!dtl])*10', kf='=([BS!ofl]+[BS!prov]+[BS!dtl])*10')
mn('tl', 'Total liabilities & equity', 'BS!tl', True)
mn('loans', 'Loans (net)', 'BS!loans')
mn('inv', 'Investments', 'BS!inv')
mn('deriv', 'Derivative assets', 'BS!deriv')
mn('fa', 'Fixed assets', 'BS!fa')
mn('otha', 'Other assets', 'BS!oth_a')
mn('cash', 'Cash & bank balances', 'BS!cash')
mn('ta', 'Total assets', 'BS!ta', True)
mn('port', 'Memo: gross loan principal', 'DA!port', True)
mn('disb', 'Memo: Disbursements', 'DA!disb', kk=False)

rtsec('Growth Matrix (%, YoY)')
for key, label in [('int', 'Interest income'), ('fc', 'Finance costs'), ('nii', 'Net interest income'),
                   ('nonint', 'Non-interest income'), ('nti', 'Net total income'), ('opex', 'Operating expenditure'),
                   ('ppop', 'PPOP'), ('pbt', 'PBT'), ('pat', 'PAT'), ('nw', 'Net worth'),
                   ('borr', 'Borrowings'), ('loans', 'Loans (net)'), ('ta', 'Total assets'), ('port', 'Gross loan principal')]:
    rt.row('g_' + key, label + ' growth', f=G(key), fmt=PCT)
rt.row('g_disb', 'Disbursements growth', f=G('disb'), fmt=PCT)

rtsec('Asset Quality')
rt.row('gnpa', 'Gross Stage 3 / GNPA (%)', f='=[AQ!gnpa_p]', kf='=[AQ!gnpa_p]', fmt=PCT)
rt.row('nnpa', 'Net Stage 3 / NNPA (%)', f='=[AQ!nnpa_p]', kf='=[AQ!nnpa_p]', fmt='0.000%')
rt.row('pcr', 'Stage-3 provision coverage (%)', f='=[AQ!pcr]', kf='=[AQ!pcr]', fmt=PCT)
rt.row('ecl3', 'Stage-3 ECL (Rs Mn)', f='=[AQ!ecl3]*10', kf='=[AQ!ecl3]*10')
rt.row('cc', 'Credit cost (%, of average gross principal; negative = reversal)', f='=[PL!cc]', fmt=PCT)
rt.row('cca', 'Credit cost (%, of average total assets)', f='=[PL!cca]', fmt=PCT)

rtsec('Yields, Costs & Margins')
rt.row('yld', 'Yield on average loan principal (%)', f='=[SP!yld]', fmt=PCT)
rt.row('cof', 'Cost of borrowings (%, finance costs / average book borrowings)', f='=[SP!cof]', fmt=PCT)
rt.row('spr', 'Spread (%)', f='=[yld]-[cof]', fmt=PCT, bold=True)
rt.row('yta', 'Yield on average interest-earning assets (%, loans + investments + cash)',
       f='=[int]/AVERAGE(([loans@p]+[inv@p]+[cash@p]),([loans]+[inv]+[cash]))', fmt=PCT)
rt.row('nim', 'NIM (%) = NII / average interest-earning assets',
       f='=[nii]/AVERAGE(([loans@p]+[inv@p]+[cash@p]),([loans]+[inv]+[cash]))', fmt=PCT)
rt.row('niita', 'NII / average total assets (%)', f='=[nii]/AVERAGE([ta@p],[ta])', fmt=PCT)
rt.row('ntita', 'Net total income / average total assets (%)', f='=[nti]/AVERAGE([ta@p],[ta])', fmt=PCT)

rtsec('Operating, Leverage & Capital')
rt.row('cti', 'Cost to income (%)', f='=[PL!cti]', fmt=PCT)
rt.row('opa', 'Opex / average total assets (%)', f='=[PL!opa]', fmt=PCT)
rt.row('feeshare', 'Non-interest income / net total income (%)', f='=[nonint]/[nti]', fmt=PCT)
rt.row('de', 'Debt-equity (x)', f='=[borr]/[nw]', kf='=[borr]/[nw]', fmt=XR)
rt.row('lev', 'Leverage: total assets / net worth (x)', f='=[ta]/[nw]', kf='=[ta]/[nw]', fmt=XR)
rt.row('crar', 'CRAR (%)', f='=[CA!crar]', kf='=[CA!crar]', fmt=PCT)
rt.row('t1', 'Tier I (%)', f='=[CA!t1r]', kf='=[CA!t1r]', fmt=PCT)
rt.row('dens', 'RWA / total assets (%)', f='=[CA!dens]', kf='=[CA!dens]', fmt=PCT)

rtsec('Valuation Table')
rt.row('v_pat', 'Net profit (Rs Mn)', f='=[pat]', bold=True)
rt.row('v_sh', 'Shares in issue (Mn, FV Rs 10)', f='=[BS!shares]*10', kf='=[BS!shares]*10')
rt.row('v_eps', 'EPS (Rs)', f='=[PL!eps]', bold=True)
rt.row('v_epsg', 'EPS growth (%)', f='=IFERROR([v_eps]/[PL!eps@p]-1,"n/m")', fmt=PCT)
rt.row('v_pe', 'P/E (x)', f='=IF(ISNUMBER($B$3),$B$3/[v_eps],"n.m.")', fmt=XR)
rt.row('v_bv', 'Book value per share excl. perpetual bonds (Rs)', f='=([nw]-[perp])/[v_sh]', kf='=([nw]-[perp])/[v_sh]')
rt.row('v_pbv', 'P/BV (x)', f='=IF(ISNUMBER($B$3),$B$3/[v_bv],"n.m.")', fmt=XR)
rt.row('v_abv', 'Adjusted BV per share (Rs) = (net worth - perpetual bonds - net Stage 3) / shares',
       f='=([nw]-[perp]-[AQ!nnpa]*10)/[v_sh]', kf='=([nw]-[perp]-[AQ!nnpa]*10)/[v_sh]')
rt.row('v_pabv', 'P/ABV (x)', f='=IF(ISNUMBER($B$3),$B$3/[v_abv],"n.m.")', fmt=XR)
rt.row('v_roaa', 'RoAA (%)', f='=[pat]/AVERAGE([ta@p],[ta])', fmt=PCT, bold=True, shade=True)
rt.row('v_roae', 'RoAE (%)', f='=[pat]/AVERAGE([nw@p],[nw])', fmt=PCT, bold=True, shade=True)
rt.row('v_roae_n', 'RoAE at a normalised 21% tax rate (%)', f='=[PL!pat_n]*10/AVERAGE([nw@p],[nw])', fmt=PCT)
rt.row('v_dps', 'Dividend per share (Rs)', f='=[PL!dps]')
rt.row('v_dy', 'Dividend yield (%)', f='=IF(ISNUMBER($B$3),[v_dps]/$B$3,"n.m.")', fmt=PCT)
rt.note('EPS: reported basic for actuals; (PAT - perpetual-bond coupon) / period-end shares for forecasts. Book value excludes the '
        'Rs 1,442 Cr perpetual bonds (company-reported book value of Rs 109.78 at Mar-26 includes them: see Balance Sheet). '
        'FY26A RoAE of ~20% is inflated by the Rs 1,459 Cr deferred-tax credit and a Rs 936 Cr fair-value loss; the '
        'normalised-tax row removes the tax distortion only.')

rtsec('Du Pont Decomposition (% of average total assets)')


def dp(key, label, src, bold=False):
    rt.row(key, label, f=f'=[{src}]/AVERAGE([ta@p],[ta])', fmt=PCT, bold=bold)


dp('d_int', 'Interest income', 'int')
dp('d_fc', 'Less: finance costs', 'fc')
rt.row('d_nii', 'Net interest margin', f='=[d_int]-[d_fc]', fmt=PCT)
dp('d_oth', 'Add: non-interest & other income', 'nonint')
dp('d_opex', 'Less: operating expenses', 'opex')
dp('d_imp', 'Less: credit cost (negative = reversal)', 'imp')
rt.row('d_pbt', 'PBT margin', f='=[d_nii]+[d_oth]-[d_opex]-[d_imp]', fmt=PCT)
dp('d_tax', 'Less: tax', 'tax')
rt.row('d_roa', 'RoAA', f='=[d_pbt]-[d_tax]', fmt=PCT, bold=True)
rt.row('d_lev', 'Equity multiplier (average assets / average net worth)',
       f='=AVERAGE([ta@p],[ta])/AVERAGE([nw@p],[nw])', fmt=XR)
rt.row('d_roe', 'RoAE = RoAA x multiplier', f='=[d_roa]*[d_lev]', fmt=PCT, bold=True, shade=True)

###############################################################################
# Executive Summary
###############################################################################
es = Sheet('ES', 'HOUSING & URBAN DEVELOPMENT CORPORATION LTD (HUDCO) - FINANCIAL MODEL - EXECUTIVE SUMMARY')
ws = es.ws


def textrow(label, text, height=None):
    r = es.r
    ws[f'A{r}'] = label
    ws[f'A{r}'].font = F('x', True)
    ws[f'A{r}'].alignment = Alignment(vertical='top', wrap_text=True)
    ws[f'B{r}'] = text
    ws[f'B{r}'].font = F('x')
    ws[f'B{r}'].alignment = Alignment(wrap_text=True, vertical='top')
    ws.merge_cells(f'B{r}:I{r}')
    ws.row_dimensions[r].height = height or max(15, 13.5 * (len(text) // 110 + 1))
    es.r += 1


es.r = 3
es.note('Government-owned infrastructure and housing financier (NSE: HUDCO / BSE: 540530). Standalone Ind-AS model, Rs Crore '
        '(Ratios tab Rs Mn). FY23A-FY26A audited; FY27E-FY30E rebased to H1FY27 actuals and the Q2FY27 earnings-call guidance '
        '(6-Nov-2026). Sources are listed in HUDCO_Financial_Data_Extract.md.')
es.section('1. Company Snapshot')
textrow('Business', 'Navratna PSU (Govt of India 75%; MoHUA holds the entire promoter stake) registered as an NBFC-Infrastructure '
        'Finance Company; moved to the NBFC Upper Layer by RBI in Aug-2026. Lends to state governments, parastatals and urban '
        'local bodies for urban infrastructure (74% of the book) and affordable housing (26%); ~99% of the loan book is '
        'government / agency exposure. One reportable segment; 20 regional offices and 613 employees. A Rs 20,000 Cr loan to '
        'BMTPC (EBR), funded by GoI fully-serviced bonds, earns ~40 bp spread and is guided to run off by FY2028-29.')
textrow('Scale & growth', 'Loan principal Rs 160,724 Cr at Mar-26 (+28.8%; FY23A-26A CAGR 25.7%) and Rs 186,111 Cr at Sep-26 '
        '(+28.7% YoY). FY26A sanctions Rs 164,758 Cr and disbursements Rs 51,194 Cr (+27.9%); H1FY27 disbursements Rs 35,372 Cr '
        '(+37%). Borrowings Rs 164,377 Cr at Sep-26; ECB/ODA now 18% of the total after the RBI forex-swap window.')
textrow('Profitability', 'FY26A PAT Rs 4,034 Cr (+48.9%) includes a Rs 1,459 Cr net deferred-tax credit and a Rs 937 Cr FX / fair-'
        'value loss; PBT Rs 3,221 Cr (-11.4%). H1FY27 PAT Rs 1,762 Cr (+31.5%), RoA 1.95%, RoE 15.35%; NIM 2.64% incl. EBR '
        '(2.93% ex-EBR), spread 1.76% (1.96%).')
textrow('Asset quality', 'GNPA 0.71% and NNPA 0.04% at Sep-26 (Rs 1,314 Cr / Rs 82 Cr), PCR 93.8%; Stage 2 ~8.7% of the book on '
        'a government-agency exposure with minimal ECL. Net ECL reversals of Rs 74-411 Cr a year since FY23A.')
textrow('Capital & funding', 'CRAR 32.55% (CET1 30.12%) at Sep-26, 39.93% at Mar-26 after the Rs 1,442 Cr perpetual bonds. Rated '
        'AAA domestically; borrowing mix at Sep-26: bank loans 43%, bonds 36%, ECB/ODA 18%, refinance 3%. Dividend policy: '
        'higher of 30% of PAT or 5% of net worth (FY26A Rs 6.05 per share).')
textrow('Ownership & management', 'CMD Sanjay Kulshrestha; Director Finance Daljeet Singh Khatri; Director Corporate Planning M. '
        'Nagaraj; ED Finance Achal Gupta. Government of India 75%; balance with institutions and retail.')

es.section('2. Management Guidance (Q2FY27 call, 6-Nov-2026)')
textrow('Growth', 'Loan book ~Rs 2 lakh Cr by Mar-27 and Rs 3 lakh Cr by 2030; FY27 disbursement target Rs 65,000 Cr; sanctions '
        '~Rs 1 lakh Cr per half-year, Rs 3-4 lakh Cr pipeline (PPP sanctions Rs 9,000 Cr: Dharavi, HAM roads, renewables).')
textrow('Margins', 'Spread ~2% and NIM >=3% ex-EBR; yields rising (MCLR +15 bp, ~Rs 20,000 Cr reset in H1, moving to quarterly '
        'reset). Forex-swap borrowings at ~6.5-6.75% ($2 bn raised, >$3 bn targeted by 31-Dec); no bond raising while yields '
        'are ~8%; no further FX translation loss.')
textrow('Credit & returns', 'Credit cost negative for 1-2 more years; target zero net NPA; RoA 2.0-2.2%; tax ~21%.')
textrow('Regulatory / policy', 'Upper-Layer compliance (no big impact); Urban Challenge Fund Rs 1 lakh Cr and UIWIN as '
        'pipeline drivers; ~1 lakh sq m of asset monetisation over three years.')

es.section("3. Model Output (live-linked)", years=True, k='FY22A memo')


def out(key, label, src, fmt=NUM, bold=False):
    es.row(key, label, f=f'=[{src}]', fmt=fmt, bold=bold)


out('port', 'Gross loan principal (Rs Cr)', 'DA!port', NUM0, True)
out('portg', 'Loan book growth', 'DA!port_g', PCT)
out('disb', 'Disbursements (Rs Cr)', 'DA!disb', NUM0)
out('loans', 'Net loans (Rs Cr)', 'BS!loans', NUM0)
out('nii', 'Net interest income (Rs Cr)', 'PL!nii')
out('nti', 'Net total income (Rs Cr)', 'PL!nti')
out('ppop', 'PPOP (Rs Cr)', 'PL!ppop')
out('pbt', 'PBT (Rs Cr)', 'PL!pbt')
out('pat', 'PAT (Rs Cr)', 'PL!pat', NUM, True)
out('patg', 'PAT growth', 'PL!pat_g', PCT)
out('nw', 'Net worth incl. perpetual bonds (Rs Cr)', 'BS!nw', NUM0)
out('spr', 'Spread (model basis, incl. EBR)', 'SP!spread_m', PCT)
out('cti', 'Cost to income', 'PL!cti', PCT)
out('gnpa', 'GNPA', 'AQ!gnpa_p', PCT)
out('nnpa', 'NNPA', 'AQ!nnpa_p', '0.000%')
out('roa', 'RoAA', 'RT!v_roaa', PCT, True)
out('roe', 'RoAE', 'RT!v_roae', PCT, True)
out('crar', 'CRAR', 'CA!crar', PCT)
out('eps', 'EPS (Rs)', 'RT!v_eps', NUM, True)
out('bvps', 'Book value per share excl. perpetual bonds (Rs)', 'RT!v_bv')
out('pe', 'P/E at CMP (x)', 'RT!v_pe', XR)
out('pbv', 'P/BV at CMP (x)', 'RT!v_pbv', XR)
es.row('chk', 'Balance-sheet CHECK (0 = ties)', f='=[BS!chk]')

es.section('4. Key Judgements & Risks')
textrow('Spread', 'Spread is thin (model ~1.8-1.9% incl. EBR) so each 10 bp of cost of funds is ~Rs 160-230 Cr of PBT. The '
        'forex-swap window supplies sub-7% money but all FX borrowing is hedged; hedge MTM sits in derivative assets / '
        'liabilities. Model assumes no further fair-value loss.')
textrow('Credit cost', 'FY27E-28E carry a net reversal (HUDCO has reversed provisions every year since FY22A); the cover is '
        'already ~94% on Stage 3. If the reversal does not recur, FY27E PBT would be ~Rs 100 Cr lower.')
textrow('Growth funding', 'Borrowings / net loans rise from 0.88x to 0.90x; CRAR drifts from 32.5% (Sep-26) to ~27% by FY30E with '
        'no capital raise. A fresh perpetual or government capital infusion is not modelled.')
textrow('Dividend', 'Payout held at 31% of PAT (DIPAM floor of 30% of PAT or 5% of net worth). Cash dividend paid in a year '
        'is 21% of the prior-year declaration plus 79% of the current-year declaration.')

es.section('5. Tab Map')
for name, desc in [
    ('Ratios', 'Rs Mn P&L and balance sheet, growth, asset quality, margins, valuation (CMP in B3), Du Pont.'),
    ('Segment Profile', 'Loan-book mix, live yield and cost-of-funds builds, company incl. / excl. EBR ratios, borrowing profile.'),
    ('PL / BS', 'Audited FY23A-26A (FY22A memo) and FY27E-30E forecast with driver blocks; cash is the balancing item.'),
    ('Disbursement-AUM', 'Loan-book roll-forward (ex-EBR and EBR), sanctions, disbursements, franchise productivity.'),
    ('Quarterly', 'Q1FY26-Q2FY27 in detail with QoQ, YoY, H1 comparison and check rows.'),
    ('Asset Quality', 'GNPA / NNPA / coverage, credit cost, Ind-AS stage table.'),
    ('Capital Adequacy', 'Disclosed Tier I / Tier II / RWA and forecast CRAR.'),
    ('Q2FY27 Guidance Map', 'Each guidance item mapped to its model driver and FY27E / FY28E output.')]:
    textrow(name, desc)

###############################################################################
# resolve all formulas
###############################################################################
for code, s in REG.items():
    s.resolve(QTR_PREV if code == 'QT' else ANNUAL_PREV)

###############################################################################
# Guidance Map
###############################################################################
gm = wb.create_sheet(SHEETS['GM'])
gm.sheet_view.showGridLines = False
gm['A1'] = 'HUDCO - Q2FY27 management guidance mapped to model drivers'
gm['A1'].font = F('title')
heads = ['Parameter', 'Management guidance (Q2FY27 call, 6-Nov-2026)', 'Model driver (cell)', 'FY27E', 'FY28E',
         'How applied / comment']
for i, h in enumerate(heads):
    c = gm.cell(row=3, column=i + 1, value=h)
    c.font = F('x', True)
    c.fill = PatternFill("solid", fgColor="BDD7EE")
    c.alignment = Alignment(wrap_text=True, vertical='center')
for col, w in zip('ABCDEF', [30, 48, 30, 12, 12, 66]):
    gm.column_dimensions[col].width = w


def drv(code, key):
    s = REG[code]
    return f"{SHEETS[code]}!F{s.rows[key]}:G{s.rows[key]}"


def lk(code, key, col):
    return f"='{SHEETS[code]}'!{col}{REG[code].rows[key]}"


items = [
    ('Loan book (principal, Rs Cr)', '~Rs 2 lakh Cr by Mar-27; Rs 3 lakh Cr by 2030', ('DA', 'exebr_g'), ('DA', 'port'), NUM0,
     'Ex-EBR growth 27.9% / 20% (H1 already +18%); EBR Rs 20,000 Cr held then run off from FY28E. FY30E ~Rs 2.9 lakh Cr.'),
    ('Loan book growth', 'Implied ~24% FY27', ('DA', 'exebr_g'), ('DA', 'port_g'), PCT, 'Output (incl. EBR).'),
    ('Disbursements (Rs Cr)', 'FY27 internal target Rs 65,000 Cr (H1: Rs 35,372 Cr)', ('DA', 'runoff'), ('DA', 'disb'), NUM0,
     'Output of net book growth plus 17.5% run-off; sits just below the internal target.'),
    ('Sanctions (Rs Cr)', '~Rs 1 lakh Cr per half-year; pipeline Rs 3-4 lakh Cr', ('DA', 'sanc_g'), ('DA', 'sanc'), NUM0,
     'Memo only; H1FY27 actual Rs 104,592 Cr.'),
    ('Loan yield', 'Rising: MCLR +15 bp, ~Rs 20,000 Cr reset in H1, shift to quarterly reset', ('SP', 'yld'), ('SP', 'yld'), PCT,
     'FY27E 8.90% (Q2FY27 ~9.0%); FY28E +15 bp.'),
    ('Cost of funds', 'Forex-swap funding at ~6.5-6.75%; bank loans ~7.25%; no bonds while yields ~8%', ('SP', 'r_b'), ('SP', 'cof'), PCT,
     'Output is blended book cost of borrowings.'),
    ('Spread', '~2% ex-EBR (H1FY27: 1.96% ex / 1.76% incl.)', ('SP', 'yld'), ('SP', 'spread_m'), PCT,
     'Model basis incl. EBR; EBR (~40 bp spread) run-off lifts it from FY28E.'),
    ('NIM', '>=3% ex-EBR (H1FY27: 2.93% ex / 2.64% incl.)', ('SP', 'yld'), ('RT', 'nim'), PCT,
     'Model basis incl. EBR (NII / average interest-earning assets).'),
    ('Fair-value / FX result (Rs Cr)', 'Zero FX translation loss going forward', ('PL', 'fv'), ('PL', 'fv'), NUM, 'Held at nil.'),
    ('Credit cost', 'Negative for 1-2 more years; PCR ~95%', ('PL', 'a_cc'), ('PL', 'imp'), NUM,
     'Net reversal Rs ~100 Cr in FY27E, small in FY28E; turns to a charge from FY29E.'),
    ('GNPA', '0.71% at Sep-26; residual ~Rs 1,200 Cr mostly NCLT / DRT', ('AQ', 'gnpa_p'), ('AQ', 'gnpa_p'), PCT, '0.55% / 0.45%.'),
    ('NNPA', 'Target zero net NPA (0.04% at Sep-26)', ('AQ', 'pcr'), ('AQ', 'nnpa_p'), '0.000%', 'PCR held at 94%.'),
    ('Tax rate', '~21%', ('PL', 'a_etr'), ('PL', 'etr'), PCT, 'ETR 21% (no repeat of the FY26A deferred-tax credit).'),
    ('RoA', '2.0-2.2%', None, ('RT', 'v_roaa'), PCT, 'Output on average total assets; model sits at ~1.9%, a little below the guided range (H1FY27 company basis 1.95%) - conservative.'),
    ('PAT (Rs Cr)', 'Not guided', None, ('PL', 'pat'), NUM, 'H1FY27A Rs 1,762 Cr.'),
    ('PAT growth', 'Not guided', None, ('PL', 'pat_g'), PCT, 'FY27E vs FY26A is distorted by the deferred-tax credit.'),
    ('Dividend per share (Rs)', 'DIPAM: higher of 30% of PAT or 5% of net worth; FY27 interim Rs 2.60 so far',
     ('PL', 'a_payout'), ('PL', 'dps'), NUM, 'Payout 31%.'),
    ('CRAR', '32.55% at Sep-26; no raise discussed', ('CA', 'dens'), ('CA', 'crar'), PCT, 'Risk density rises with the Urban Infrastructure mix.'),
    ('EBR loan to BMTPC', 'Spread ~40 bp; out by FY2028-29', ('DA', 'ebr'), ('DA', 'ebr'), NUM0, 'Rs 20,000 Cr -> Rs 10,000 Cr (FY28E) -> nil (FY29E).'),
    ('PPP / PMAY / other watch items', 'PPP sanctions ~Rs 9,000 Cr (first disbursement Q3); PMAY sanctioned ~Rs 58,000 Cr; Upper-Layer rules', None, None, None,
     'Qualitative; embedded in sanction and loan-growth drivers.'),
]
r = 4
for name, guide, d, o, fmt, how in items:
    gm.cell(r, 1, name).font = F('x', True)
    gm.cell(r, 2, guide).font = F('x')
    gm.cell(r, 3, drv(*d) if d else '-').font = F('note')
    if o:
        for col, mcol in ((4, 'F'), (5, 'G')):
            c = gm.cell(r, col, lk(o[0], o[1], mcol))
            c.number_format = fmt
            c.font = F('x')
    gm.cell(r, 6, how).font = F('x')
    for col in range(1, 7):
        gm.cell(r, col).alignment = Alignment(wrap_text=True, vertical='top', indent=1 if col == 6 else 0)
    r += 1
gm.cell(r + 1, 1, 'Units: Rs Crore unless stated. FY28E items not guided by management are house assumptions. H1FY27 actuals '
                  'are on the Quarterly tab (columns J-L).').font = F('note')
gm.freeze_panes = 'A4'

for code in ['PL', 'BS', 'DA', 'SP', 'AQ', 'CA']:
    ws = REG[code].ws
    hdr_row = next(r for r in range(1, 20) if ws[f'B{r}'].value == 'FY23A')
    ws.freeze_panes = f'B{hdr_row + 1}'
for s in wb.worksheets:
    s.page_setup.orientation = 'landscape'
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 0
    s.sheet_properties.pageSetUpPr.fitToPage = True

wb._sheets.sort(key=lambda s: [SHEETS[c] for c in ORDER].index(s.title))
wb.active = 0
wb.save(OUTFILE)
print("saved:", OUTFILE)
print("sheets:", wb.sheetnames)
