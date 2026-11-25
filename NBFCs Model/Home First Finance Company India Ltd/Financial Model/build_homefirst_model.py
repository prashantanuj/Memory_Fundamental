# -*- coding: utf-8 -*-
"""
Builds "Home First Finance - Financial Model.xlsx"

House pattern (companion Aadhar Housing Finance / Aavas Financiers / Northern Arc models):
Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly,
Asset Quality, Capital Adequacy + the 'Q2FY27 Guidance Map' tab.

Home First Finance Company India Ltd (NSE HOMEFIRST / BSE 543259) - affordable HFC,
single Ind AS 108 segment, NO subsidiary (standalone is the only basis), FV Rs 2.
Reports in Rs MILLION; every tab is Rs Crore (= mn / 10) except 'Ratios' (Rs Mn).

FY23A-FY26A audited (FY22A opening memo in column K) + FY27E-FY30E forecast.
Forecast rebased to H1FY27 actuals and the Q2FY27 earnings-call guidance (28-Oct-2026).
Sources: HOMEFIRST_Financial_Data_Extract.md (this folder).

The script rebuilds the whole workbook on every run; a CMP typed into Ratios!B3 is
carried forward.  Rows are addressed by KEY (not row number): formula templates use
[key] / [key@p] (previous column) / [SHEET!key] and are resolved after layout.
"""
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
OUTFILE = os.path.join(HERE, "Home First Finance - Financial Model.xlsx")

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
pl.note('Audited Ind-AS, restated from Rs million to Rs crore. FY25A/FY26A from AR2026 (p359); FY23A/FY24A from AR2024 '
        '(p269); FY22A memo (col K, used for averages/growth) from AR2023 (p243). Home First has no subsidiary, so '
        'standalone is the only basis. Revenue and expense lines are hard-coded audited figures; subtotals are formulas '
        'and tie to the reported PBT/PAT (memo rows).')
pl.header(k='FY22A memo')

pl.section('1. Interest Income & Expense')
pl.row('int_tl', 'Interest income on term loans', h=cr([6824.97, 9696.14, 12801.59, 15734.33]), k=cr(4770.44),
       e='=[SP!m_int]')
pl.row('int_oth', 'Other interest income (treasury investments, bank deposits, interest-strip unwind)',
       h=cr([397.27, 580.76, 738.71, 905.86]), k=cr(346.51), e='=[SP!treas_inc]+[SP!eis_inc]')
pl.row('int_tot', 'Total interest income', f='=[int_tl]+[int_oth]', kf='=[int_tl]+[int_oth]', bold=True)
pl.row('int_g', 'Interest income growth (%, YoY)', f=G('int_tot'), fmt=PCT)
pl.row('fc', 'Finance costs', h=cr([3042.89, 4998.62, 7152.70, 7923.22]), k=cr(2156.67), e='=[SP!m_fc]')
pl.row('fc_g', 'Finance costs growth (%, YoY)', f=G('fc'), fmt=PCT)
pl.row('nii', 'Net Interest Income (NII = total interest income - finance costs)', f='=[int_tot]-[fc]',
       kf='=[int_tot]-[fc]', bold=True, shade=True)
pl.row('nii_g', 'NII growth (%, YoY)', f=G('nii'), fmt=PCT)
pl.row('nii_co', 'Memo: NII - company basis (term-loan interest less interest on borrowings & NCDs)',
       h=cr([3792.4, 4709.9, 5667.9, 7838.1]), k=cr(2622.0))

pl.section('2. Non-Interest & Other Income')
pl.row('fee_ins', '  Insurance commission (within fees; split disclosed FY25A-26A only)', h=[None, None, cr(331.73), cr(701.67)],
       e='=[ins_rate]*(1-[ins_cut])*[DA!avg_aum]')
pl.row('fee_oth', '  Other fee income (FY23A-24A = total fees; no split disclosed)', h=cr([104.08, 99.33, 121.26, 125.73]),
       k=cr(13.18), e='=[fee_oth@p]*(1+[feeo_g])')
pl.row('fee', 'Fees & commission income', f='=[fee_ins]+[fee_oth]', kf='=[fee_ins]+[fee_oth]')
pl.row('fee_g', 'Fee & commission income growth (%, YoY)', f=G('fee'), fmt=PCT)
pl.row('fv', 'Net gain on fair value changes (mutual-fund treasury + derivatives)', h=cr([178.81, 321.30, 351.05, 493.37]),
       k=cr(136.72), e='=[a_fv]')
pl.row('da', 'Net gain on derecognition (direct-assignment upfront)', h=cr([380.37, 631.08, 912.26, 1121.59]),
       k=cr(678.34), e='=[da@p]*(1+[a_dag])')
pl.row('da_g', 'Direct-assignment gain growth (%, YoY)', f=G('da'), fmt=PCT)
pl.row('oop', 'Other operating income (bounce / rate-reduction charges)', h=cr([24.35, 45.85, 42.87, 63.34]),
       k=cr(11.51), e='=[oop@p]*(1+[a_oopg])')
pl.row('oi', 'Other income (marketing & advertisement fees, other)', h=cr([46.13, 190.99, 92.56, 81.33]),
       k=cr(0.31), e='=[a_oi]')
pl.row('nonint', 'Total non-interest & other income', f='=[fee]+[fv]+[da]+[oop]+[oi]',
       kf='=[fee]+[fv]+[da]+[oop]+[oi]', bold=True)
pl.row('nonint_g', 'Non-interest income growth (%, YoY)', f=G('nonint'), fmt=PCT)
pl.row('totinc', 'Memo: Total income (interest + non-interest)', f='=[int_tot]+[nonint]', kf='=[int_tot]+[nonint]')

pl.r += 1
pl.row('nti', 'Net Total Income (NTI = NII + non-interest income)', f='=[nii]+[nonint]', kf='=[nii]+[nonint]',
       bold=True, shade=True)
pl.row('nti_g', 'NTI growth (%, YoY)', f=G('nti'), fmt=PCT)

pl.section('3. Operating Expenses')
pl.row('emp', 'Employee benefits expense (incl. ESOP charge)', h=cr([1070.13, 1483.44, 1944.09, 2487.02]),
       k=cr(807.70), e='=[opex]*$E{}/$E{}')
pl.row('dep', 'Depreciation & amortisation', h=cr([90.66, 117.29, 155.30, 189.02]), k=cr(75.21),
       e='=[opex]*$E{}/$E{}')
pl.row('oe', 'Other expenses', h=cr([584.87, 712.18, 836.38, 981.64]), k=cr(404.26), e='=[opex]-[emp]-[dep]')
pl.row('opex', 'Total operating expenditure', hf='=[emp]+[dep]+[oe]', kf='=[emp]+[dep]+[oe]',
       e='=[a_opex]*AVERAGE([BS!loans@p],[BS!loans])', bold=True)
pl.row('opex_g', 'Opex growth (%, YoY)', f=G('opex'), fmt=PCT)
pl.row('cti', 'Cost to Net Total Income (%)', f='=[opex]/[nti]', fmt=PCT)
pl.row('opa', 'Opex / average total assets (%)', f='=[opex]/AVERAGE([BS!ta@p],[BS!ta])', fmt=PCT)

pl.r += 1
pl.row('ppop', 'Pre-Provisioning Operating Profit (PPOP)', f='=[nti]-[opex]', kf='=[nti]-[opex]', bold=True, shade=True)
pl.row('ppop_co', 'Memo: PPOP as presented by company (PBT + credit cost)', h=cr([3167.4, 4253.9, 5303.6, 7646.3]),
       k=cr(2513.2))
pl.row('ppop_g', 'PPOP growth (%, YoY)', f=G('ppop'), fmt=PCT)
pl.row('imp', 'Impairment on financial instruments (credit cost)', h=cr([215.23, 254.32, 287.68, 568.78]),
       k=cr(250.22), e='=[a_cc]*AVERAGE([AQ!gross@p],[AQ!gross])')
pl.row('imp_g', 'Impairment growth (%, YoY)', f=G('imp'), fmt=PCT)
pl.row('cc', 'Credit cost / average gross on-book loans (%)', f='=[imp]/AVERAGE([AQ!gross@p],[AQ!gross])', fmt=PCT)
pl.row('cca', 'Credit cost / average total assets (%) - company guidance basis (~40 bps)',
       f='=[imp]/AVERAGE([BS!ta@p],[BS!ta])', fmt=PCT)

pl.r += 1
pl.row('pbt', 'Profit Before Tax', f='=[ppop]-[imp]', kf='=[ppop]-[imp]', bold=True, shade=True)
pl.row('pbt_rep', 'Memo: PBT as reported (audited)', h=cr([2952.20, 3999.60, 5015.88, 7077.54]), k=cr(2262.95))
pl.row('pbt_g', 'PBT growth (%, YoY)', f=G('pbt'), fmt=PCT)

pl.section('Tax')
pl.row('tax_c', 'Current tax', h=cr([714.51, 944.59, 1138.98, 1663.31]), k=cr(446.83), e='=[a_etr]*[pbt]')
pl.row('tax_d', 'Deferred tax charge / (credit)', h=cr([-45.23, -2.16, 56.22, 10.40]), k=cr(75.27), e=[0, 0, 0, 0])
pl.row('tax_p', 'Tax pertaining to earlier years', h=[0, 0, 0, 0], k=cr(-120.13), e=[0, 0, 0, 0])
pl.row('tax', 'Total tax expense', f='=[tax_c]+[tax_d]+[tax_p]', kf='=[tax_c]+[tax_d]+[tax_p]', bold=True)
pl.row('etr', 'Effective tax rate (%)', f='=[tax]/[pbt]', fmt=PCT)

pl.r += 1
pl.row('pat', 'Profit After Tax (PAT)', f='=[pbt]-[tax]', kf='=[pbt]-[tax]', bold=True, shade=True)
pl.row('pat_rep', 'Memo: PAT as reported (audited)', h=cr([2282.92, 3057.17, 3820.68, 5403.83]), k=cr(1860.98))
pl.row('pat_g', 'PAT growth (%, YoY)', f=G('pat'), fmt=PCT)
pl.row('oci', 'Other comprehensive income (net of tax)', h=cr([-1.41, -2.29, -48.59, -6.87]), e=[0, 0, 0, 0])
pl.row('tci', 'Total comprehensive income', f='=[pat]+[oci]', bold=True)

pl.section('Dividend')
pl.row('dps', 'Dividend per share declared for the year (Rs, FV Rs 2)', h=[2.60, 3.40, 3.70, 5.20], k=0,
       e='=[a_payout]*[pat]/[shares]')
pl.row('div', 'Dividend declared for the year (Rs Cr)', f='=[dps]*[shares]', kf='=0')
pl.row('div_paid', 'Dividend paid in the year (Rs Cr; prior-year dividend, paid after AGM)', h=cr([0, 228.9, 301.23, 381.67]),
       e='=[div@p]')
pl.row('payout', 'Payout ratio (%, declared / PAT)', f='=[div]/[pat]', fmt=PCT)

pl.section('Per-Share Data')
pl.row('shares', 'Period-end shares outstanding (Cr, FV Rs 2)', f='=[BS!shares]', kf='=[BS!shares]', fmt=NUM)
pl.row('eps', 'EPS (Rs) - reported basic (A) / PAT / period-end shares (E)', hf='=[eps_rep]', kf='=[eps_rep]', e='=[pat]/[shares]',
       bold=True, shade=True)
pl.row('eps_rep', 'EPS as reported - basic (Rs, weighted-average shares)', h=[26.01, 34.65, 42.83, 52.35], k=21.26)
pl.row('eps_pe', 'Memo: PAT / period-end shares (all years)', f='=[pat]/[shares]')

pl.section('Assumptions - P&L Drivers (FY27E-30E)', years=True)
pl.row('ins_rate', 'Insurance commission, % of average gross AUM (before regulatory change)',
       h=[None, None, '=[fee_ins]/[DA!avg_aum]', '=[fee_ins]/[DA!avg_aum]'], e=pc([0.49, 0.50, 0.50, 0.50]), fmt=PCT)
pl.row('ins_cut', 'Regulatory haircut on insurance commission (%) - draft circular, from FY28E', e=pc([0, 55, 55, 55]), fmt=PCT)
pl.row('feeo_g', 'Other fee income growth (%)', e=pc([22, 22, 20, 20]), fmt=PCT)
pl.row('a_fv', 'Net gain on fair value changes (Rs Cr, absolute)', e=[52.0, 55.0, 60.0, 65.0])
pl.row('a_dag', 'Direct-assignment gain growth (%)', e=pc([33, 28, 18, 17]), fmt=PCT)
pl.row('a_oopg', 'Other operating income growth (%)', e=pc([35, 25, 22, 20]), fmt=PCT)
pl.row('a_oi', 'Other income (Rs Cr, absolute)', e=[4.0, 4.0, 4.5, 5.0])
pl.row('a_opex', 'Opex, % of average net on-book loans',
       h=['=[opex]/AVERAGE([BS!loans@p],[BS!loans])'] * 4, e=pc([2.97, 2.84, 2.73, 2.64]), fmt=PCT)
pl.row('a_cc', 'Credit cost, % of average gross on-book loans', h=['=[cc]'] * 4, e=pc([0.45, 0.44, 0.43, 0.42]), fmt=PCT)
pl.row('a_etr', 'Effective tax rate (%)', h=['=[etr]'] * 4, e=pc([23.4, 23.5, 23.6, 23.6]), fmt=PCT)
pl.row('a_payout', 'Dividend payout (%, of PAT)', h=['=[payout]'] * 4, e=pc([10.0, 10.5, 11.0, 11.5]), fmt=PCT)
pl.note('Basis for FY27E-30E (Q2FY27 call, 28-Oct-2026, plus H1FY27 actuals - PAT Rs 330 Cr, +31.6% YoY): spread held at '
        '5.0-5.25%; opex/assets ~2.6% in FY27 and ~10 bps lower each year (driver here is on net loans to avoid a '
        'circular cash-plug link; see row "Opex / average total assets" for the guided metric); credit cost ~40 bps of '
        'assets; draft insurance-distribution circular (management: ~35 bps RoA hit, ~10 bps recovered via IRDAI '
        'concession, ~20 bps to be made up through LAP, assignment and pricing) modelled as a 55% haircut to insurance '
        'commission from FY28E, partly offset by faster assignment gains and +10 bps yield. Tax ~23.5% (FY26A 23.6%, '
        'H1FY27 23.2%). Dividend payout ~10-11.5% (FY26A 10.0%).')

# employee / D&A forecast split follows the FY26A mix
for key in ('emp', 'dep'):
    pl.pending = [(r, c, (v.format(pl.rows[key], pl.rows['opex']) if r == pl.rows[key] and c in E else v), fm, b)
                  for r, c, v, fm, b in pl.pending]

###############################################################################
# BS
###############################################################################
bs = Sheet('BS', 'BALANCE SHEET - STANDALONE (Rs Cr)')
bs.note('Audited Ind-AS, restated from Rs million. FY25A/FY26A from AR2026 (p358); FY24A and restated FY23A from AR2024 '
        '(p268); FY22A opening (col K) from AR2023 (p242). Every historical column ties to reported Total Assets. '
        'FY27E-30E: "Cash & bank balances" is the balancing item, CHECK row = 0.00.')
bs.header(k='FY22A memo')
bs.section('Liabilities & Equity')
bs.row('esc', 'Equity share capital (FV Rs 2)', h=cr([176.03, 177.03, 180.11, 208.66]), k=cr(175.27), e='=[shares]*[fv_ps]')
bs.row('oth_eq', 'Other equity', h=cr([17997.36, 21037.82, 25032.71, 43356.73]), k=cr(15561.58),
       e='=[oth_eq@p]+[PL!pat]+[PL!oci]+[a_esop]-[PL!div_paid]')
bs.row('nw', 'Net worth', f='=[esc]+[oth_eq]', kf='=[esc]+[oth_eq]', bold=True, shade=True)
bs.row('debt', 'Debt securities (NCDs)', h=cr([3469.49, 2775.28, 2848.39, 2274.43]), k=cr(1687.82),
       e='=[borr_tot]*[a_ncd]')
bs.row('borr', 'Borrowings other than debt securities (banks, NHB, ECB, NBFC)', h=cr([44665.24, 70245.74, 92658.60, 103626.05]),
       k=cr(32979.85), e='=[borr_tot]-[debt]')
bs.row('borr_nhb', '  of which: NHB refinance (memo)', h=cr([9129.86, 15696.42, 18643.71, 19484.08]), k=cr(11942.85))
bs.row('borr_tot', 'Total borrowings', hf='=[debt]+[borr]', kf='=[debt]+[borr]', e='=[a_lev]*[loans]', bold=True)
bs.row('oth_l', 'Other liabilities & provisions (payables, other financial, derivative, tax, provisions)',
       h=cr([1081.49, 1103.69, 1396.91, 2199.51]), k=cr(764.13), e='=[a_othl]*[loans]')
bs.row('tl', 'Total Liabilities & Equity', f='=[nw]+[borr_tot]+[oth_l]', kf='=[nw]+[borr_tot]+[oth_l]', bold=True, shade=True)

bs.section('Assets')
bs.row('loans', 'Loans (net of ECL allowance)', h=cr([59957.00, 81434.38, 106487.00, 131326.13]), k=cr(43048.66),
       e='=[DA!net]')
bs.row('inv', 'Investments (government securities, mutual funds)', h=cr([2807.99, 3788.13, 3602.37, 8122.34]), k=0,
       e='=[a_inv]*[borr_tot]')
bs.row('fa', 'Fixed assets (PPE, right-of-use, intangibles, CWIP)', h=cr([257.72, 302.11, 461.14, 559.00]), k=cr(202.32),
       e='=[fa@p]*(1+[a_fag])')
bs.row('oth_a', 'Other assets (interest-strip receivable, derivative, receivables, tax, other)',
       h=cr([1382.80, 1599.85, 2183.84, 3247.68]), k=cr(1239.18), e='=[a_otha]*[loans]')
bs.row('cash', 'Cash, cash equivalents & other bank balances (balancing item)', h=cr([2984.10, 8215.09, 9382.37, 8410.23]),
       k=cr(6678.49), e='=[tl]-[loans]-[inv]-[fa]-[oth_a]')
bs.row('ta', 'Total Assets', f='=[loans]+[inv]+[fa]+[oth_a]+[cash]', kf='=[loans]+[inv]+[fa]+[oth_a]+[cash]',
       bold=True, shade=True)
bs.r += 1
bs.row('ta_rep', 'Memo: reported Total Assets (audited)', h=cr([67389.61, 95339.56, 122116.72, 151665.38]), k=cr(51168.65))
r_chk = bs.row('chk', 'CHECK: Total Assets - Total Liabilities & Equity (must = 0)', f='=ROUND([ta]-[tl],4)',
               kf='=ROUND([ta]-[tl],4)')
bs.row('chk_rep', 'CHECK: model Total Assets - reported (historical, rounding only)', hf='=ROUND([ta]-[ta_rep],2)',
       kf='=ROUND([ta]-[ta_rep],2)')

bs.section('Per-share inputs')
bs.row('shares', 'Period-end shares outstanding (Cr)', hf='=[esc]/$B${fv}', kf='=[esc]/$B${fv}', e='=[shares@p]+[a_shr]')
bs.row('bvps', 'Book value per share (Rs)', f='=[nw]/[shares]', kf='=[nw]/[shares]')

bs.section('Assumptions - Balance Sheet Drivers (FY27E-30E)', years=True)
bs.row('a_lev', 'Total borrowings / net loans (x)', h=['=[borr_tot]/[loans]'] * 4, e=[0.820, 0.840, 0.855, 0.865], fmt=XR)
bs.row('a_ncd', 'Debt securities, % of total borrowings', h=['=[debt]/[borr_tot]'] * 4, e=pc([3.0, 3.0, 3.0, 3.0]), fmt=PCT)
bs.row('a_othl', 'Other liabilities & provisions, % of net loans', h=['=[oth_l]/[loans]'] * 4, e=pc([1.80, 1.80, 1.80, 1.80]), fmt=PCT)
bs.row('a_inv', 'Investments, % of total borrowings', h=['=[inv]/[borr_tot]'] * 4, e=pc([5.0, 5.0, 5.0, 5.0]), fmt=PCT)
bs.row('a_fag', 'Fixed assets growth (%)', h=['=[fa]/[fa@p]-1'] * 4, e=pc([15, 15, 14, 14]), fmt=PCT)
bs.row('a_otha', 'Other assets, % of net loans', h=['=[oth_a]/[loans]'] * 4, e=pc([2.45, 2.40, 2.40, 2.40]), fmt=PCT)
bs.row('a_shr', 'Shares issued on ESOP exercise (Cr shares)', e=[0.040, 0.045, 0.045, 0.045], fmt='0.000')
bs.row('a_esop', 'ESOP charge + option-exercise premium credited to equity (Rs Cr)', e=[55.0, 55.0, 55.0, 55.0])
fv_row = bs.row('fv_ps', 'Face value per share (Rs)', h=[2, 2, 2, 2], k=2, e=[2, 2, 2, 2], fmt=NUM0)
bs.pending = [(r, c, (v.replace('{fv}', str(fv_row)) if isinstance(v, str) else v), fm, b) for r, c, v, fm, b in bs.pending]
bs.note('Borrowings / net loans: FY25A 0.90x, FY26A 0.81x (post the Apr-2025 Rs 1,250 Cr QIP), Sep-26 0.82x; re-levered gently '
        'to ~0.87x by FY30E. Investments ~5% of borrowings (FY26A 7.7% was year-end mutual-fund parking; Jun-26 2.7%, Sep-26 '
        '5.5%). ESOP credit: H1FY27 charge Rs 14.5 Cr + exercise proceeds Rs 10.7 Cr. No equity raise is modelled. The '
        'balancing cash line (~5-7% of assets) matches the liquidity buffer the company runs (Rs 2,666 Cr incl. undrawn '
        'sanctions at Sep-26).')

###############################################################################
# Disbursement-AUM
###############################################################################
da = Sheet('DA', 'AUM BUILD, DISBURSEMENTS & FRANCHISE METRICS (Rs Cr)')
da.note('AUM = on-book gross loan principal + assigned (direct-assignment) and co-lent partner-share pool still managed by '
        'the company. FY22A-26A AUM / disbursements / branches / employees: investor-presentation 10-year table. FY27E-30E: '
        'AUM growth is the primary driver; on-book loans follow from the off-book share and ECL cover.')
da.header(k='FY22A memo')
da.section('1. AUM Build')
da.row('aum_g', 'Gross AUM growth (%, YoY)', hf='=[aum]/[aum@p]-1', e=pc([26.5, 25.0, 23.5, 22.5]), fmt=PCT)
da.row('aum', 'Gross AUM (Rs Cr)', h=cr([71980, 96978, 127127, 158777]), k=cr(53803), e='=[aum@p]*(1+[aum_g])', bold=True, shade=True)
da.row('avg_aum', 'Average gross AUM', f='=AVERAGE([aum@p],[aum])')
da.row('off_pct', 'Off-book (assigned + co-lent) share of AUM (%)', hf='=[off]/[aum]', kf='=[off]/[aum]',
       e=pc([16.5, 17.0, 17.4, 17.5]), fmt=PCT)
da.row('off', 'Off-book AUM', hf='=[aum]-[gross]', kf='=[aum]-[gross]', e='=[aum]*[off_pct]')
da.row('avg_off', 'Average off-book AUM', f='=AVERAGE([off@p],[off])')
da.row('gross', 'On-book gross loans', hf='=[AQ!gross]', kf='=[AQ!gross]', e='=[aum]-[off]', bold=True)
da.row('ecl_pct', 'ECL allowance on loans, % of gross', f='=[AQ!ecl_cov]', kf='=[AQ!ecl_cov]', fmt=PCT)
da.row('net', 'On-book net loans (feeds BS)', hf='=[BS!loans]', kf='=[BS!loans]', e='=[gross]*(1-[ecl_pct])', bold=True, shade=True)
da.row('net_g', 'Net loan growth (%, YoY)', f='=[net]/[net@p]-1', fmt=PCT)

da.section('2. Disbursements & Portfolio Run-off', years=True, k='FY22A memo')
da.row('disb', 'Disbursements (Rs Cr)', h=cr([30129, 39634, 48053, 54236]), k=cr(20305), e='=[disb@p]*(1+[disb_g])', bold=True)
da.row('disb_g', 'Disbursement growth (%, YoY)', hf='=[disb]/[disb@p]-1', e=pc([27.0, 23.0, 22.0, 21.0]), fmt=PCT)
da.row('disb_aum', 'Disbursements / opening AUM (%)', f='=[disb]/[aum@p]', fmt=PCT)
da.row('runoff', 'Implied run-off (repayments, prepayment, BT-out), % of opening AUM', f='=([aum@p]+[disb]-[aum])/[aum@p]', fmt=PCT)
da.row('dav', 'Direct-assignment volume (Rs Cr, transactions in the year)', h=cr([2892, 4141, 7054, 8384]))
da.row('clv', 'Co-lending volume (Rs Cr, transactions in the year)', h=cr([892, 2137, 1533, 3074]))

da.section('3. Franchise & Productivity', years=True, k='FY22A memo')
da.row('br', 'Branches (physical, nos.)', h=[111, 133, 155, 171], k=80, e='=[br@p]+[br_add]', fmt=NUM0)
da.row('br_add', 'Branch additions (nos.)', hf='=[br]-[br@p]', e=[20, 22, 23, 25], fmt=NUM0)
da.row('emp', 'Employees (nos.)', h=[993, 1249, 1634, 1855], k=851, e=[2150, 2500, 2850, 3200], fmt=NUM0)
da.row('aum_br', 'AUM per branch (Rs Cr)', f='=[aum]/[br]')
da.row('disb_br', 'Disbursements per branch (Rs Cr)', f='=[disb]/[br]')
da.row('aum_emp', 'AUM per employee (Rs Cr)', f='=[aum]/[emp]')
da.row('pat_emp', 'PAT per employee (Rs Cr)', f='=[PL!pat]/[emp]')
da.note('Guidance (Q2FY27 call): ~25% AUM growth, i.e. about Rs 20,000 Cr by Mar-27, with 1-2% upside if tailwinds persist '
        '(Sep-26 AUM Rs 18,010 Cr, +27% YoY) - FY27E modelled at 26.5%. Branch run-rate guided 20-25 a year (10 added in '
        'H1FY27, 10-15 more in H2). H1FY27 disbursements Rs 3,333 Cr (+31.6% YoY) - FY27E +27%. Off-book share 16.6% at '
        'Mar-26 / 16.5% at Sep-26, drifted up to 17.5% as assignment is one of the levers against the insurance-commission '
        'regulation.')

###############################################################################
# Segment Profile
###############################################################################
sp = Sheet('SP', 'PRODUCT, YIELD & FUNDING PROFILE (ONE Ind AS 108 segment - housing finance)')
sp.note('Home First reports a single operating segment. In place of a segment P&L this tab carries the portfolio mix, the '
        'live yield build (drives PL interest income) and the two-instrument cost-of-funds build (drives PL finance costs).')
sp.header(k='FY22A memo')
sp.section('1. Portfolio Mix (% of AUM, year-end)')
sp.row('hl', 'Home loans', h=pc([88, 86, 84, 83]), k=pc(91), fmt=PCT)
sp.row('lap', 'Loan against property', h=pc([11, 13, 15, 16]), k=pc(7), fmt=PCT)
sp.row('shop', 'Commercial-property (shop) loans & developer finance', h=pc([1, 1, 1, 1]), k=pc(2), fmt=PCT)
sp.row('sal', 'Salaried borrowers', h=pc([69.5, 68.0, 67.9, 68.3]), k=pc(72.3), fmt=PCT)
sp.row('self', 'Self-employed borrowers', hf='=1-[sal]', kf='=1-[sal]', fmt=PCT)
sp.row('ntc', 'New-to-credit customers', h=pc([20, 17, 14, 13]), k=pc(26), fmt=PCT)
sp.row('ats', 'Average ticket size, housing loan (Rs lakh)', h=[11.0, 11.5, 11.7, 12.0], k=10.0, fmt=NUM1)
sp.row('ltv', 'LTV at origination (disclosed FY24A-26A)', h=[None, pc(55.6), pc(55.1), pc(55.7)], fmt=PCT)

sp.section('2. Yield Build - LIVE DRIVER for PL interest income (FY27E-30E)', years=True, k='FY22A memo')
sp.row('avg_loans', 'Average net loans', f='=AVERAGE([BS!loans@p],[BS!loans])')
sp.row('yld', 'Yield on average net loans (%) - implied (A) / input (E)', hf='=[PL!int_tl]/[avg_loans]',
       e=pc([13.00, 13.10, 13.07, 13.02]), fmt=PCT, bold=True)
sp.row('m_int', 'Model interest on term loans (Rs Cr)', f='=[yld]*[avg_loans]', bold=True)
sp.row('treas_base', 'Treasury base: opening cash, bank balances & investments', f='=[BS!cash@p]+[BS!inv@p]')
sp.row('treas_y', 'Yield on treasury base (%) - bank deposits + investment interest', hf='=[treas_inc]/[treas_base]',
       e=pc([2.90, 4.00, 4.00, 4.00]), fmt=PCT)
sp.row('treas_inc', 'Treasury interest income (Rs Cr)', h=cr([162.34, 343.30, 509.93, 583.39]), k=cr(127.78),
       e='=[treas_y]*[treas_base]')
sp.row('eis_y', 'Interest-strip unwind & other interest, % of average off-book AUM', hf='=[eis_inc]/[DA!avg_off]',
       e=pc([1.50, 1.45, 1.40, 1.40]), fmt=PCT)
sp.row('eis_inc', 'Interest-strip unwind & other interest income (Rs Cr)', h=cr([234.93, 237.46, 228.78, 322.47]),
       k=cr(218.73), e='=[eis_y]*[DA!avg_off]')
sp.row('chk_int', 'Check: model interest income - PL (must = 0)', f='=ROUND([m_int]+[treas_inc]+[eis_inc]-[PL!int_tot],1)')
sp.note('Treasury income is struck on the OPENING treasury balance so that the balance-sheet cash plug does not create a '
        'circular reference. Historical term-loan yield (13.25% / 13.72% / 13.62% / 13.23% FY23A-26A) tracks the company '
        '"portfolio yield" (13.1% / 13.6% / 13.5% / 13.2%) closely. FY27E 13.00% (H1FY27 run-rate ~13.0%; origination yield '
        '13.0%, no PLR change yet). FY28E +10 bps for a pass-through PLR increase and a modest LAP tilt.')

sp.section('3. Cost of Funds Build - LIVE DRIVER for PL finance costs (FY27E-30E)', years=True, k='FY22A memo')
sp.row('b_ncd', 'Debt securities - period end', f='=[BS!debt]', kf='=[BS!debt]')
sp.row('b_oth', 'Borrowings other than debt securities - period end', f='=[BS!borr]', kf='=[BS!borr]')
sp.row('b_tot', 'Total borrowings', f='=[b_ncd]+[b_oth]', kf='=[b_ncd]+[b_oth]', bold=True)
sp.row('r_ncd', 'Cost of debt securities (%)', hf='=[i_ncd]/AVERAGE([b_ncd@p],[b_ncd])', e=pc([8.35, 8.45, 8.45, 8.45]), fmt=PCT)
sp.row('r_oth', 'Cost of other borrowings (%, incl. lease & hedging cost)', hf='=[i_oth]/AVERAGE([b_oth@p],[b_oth])',
       e=pc([7.65, 7.88, 7.90, 7.90]), fmt=PCT)
sp.row('i_ncd', 'Interest on debt securities (Rs Cr)', h=cr([181.60, 270.67, 257.60, 219.51]), k=cr(202.90),
       e='=[r_ncd]*AVERAGE([b_ncd@p],[b_ncd])')
sp.row('i_oth', 'Interest on other borrowings, lease & hedging (Rs Cr)', hf='=[PL!fc]-[i_ncd]',
       e='=[r_oth]*AVERAGE([b_oth@p],[b_oth])')
sp.row('m_fc', 'Model finance costs (Rs Cr)', f='=[i_ncd]+[i_oth]', bold=True)
sp.row('cof', 'Blended cost of borrowings (%, on average)', f='=[m_fc]/AVERAGE([b_tot@p],[b_tot])', fmt=PCT, bold=True)
sp.row('spread_m', 'Model spread: loan yield - cost of borrowings (%)', f='=[yld]-[cof]', fmt=PCT, bold=True, shade=True)
sp.note('Company cost of borrowings 7.2% / 7.4% / 8.2% / 8.4% / 8.1% (FY22A-26A), 7.8% in Q1-Q2FY27; marginal cost 7.5% in '
        'Q2FY27. About 20-30% of borrowings is external-benchmark linked: management expects a 25 bp repo change to move '
        'borrowing cost ~10 bps over 3-6 months and to pass it on. FY27E 7.7% blended; FY28E ~7.9% (further transmission).')

sp.section('4. Company-Disclosed Operating Parameters (reference)', years=True, k='FY22A memo')
for key, lab, vals, kv in [
    ('co_yld', 'Portfolio yield (overall)', [13.1, 13.6, 13.5, 13.2], 12.8),
    ('co_cob', 'Cost of borrowing (overall)', [7.4, 8.2, 8.4, 8.1], 7.2),
    ('co_spr', 'Spread (overall)', [5.7, 5.4, 5.1, 5.1], 5.6),
    ('co_sprx', 'Spread (excluding co-lending) - guidance basis 5.0-5.25%', [5.7, 5.5, 5.2, 5.3], 5.6),
    ('co_cti', 'Cost to income', [35.7, 35.3, 35.8, 32.5], 34.0),
    ('co_cc', 'Credit cost (on average total assets)', [0.3, 0.3, 0.3, 0.4], 0.5),
    ('co_roa', 'Return on assets', [3.9, 3.8, 3.5, 3.9], 3.6),
    ('co_roe', 'Return on equity', [13.5, 15.5, 16.5, 15.7], 11.8),
]:
    sp.row(key, lab, h=pc(vals), k=pc(kv), fmt=PCT)
sp.note('FY22A RoA/RoE are the company "adjusted" figures excluding a one-time deferred-tax reversal.')

sp.section('5. Funding Mix (% of total funding incl. off-book) and State Mix (% of gross loan assets)')
sp.header(['Mar-25', 'Mar-26', 'Sep-26'], ['B', 'C', 'D'])
for key, lab, vals in [
    ('fm_da', 'Direct assignment', [13, 16, 16]), ('fm_cl', 'Co-lending', [3, 5, 4]), ('fm_ecb', 'ECB', [3, 4, 5]),
    ('fm_ncd', 'NCD', [2, 2, 2]), ('fm_nhb', 'NHB refinance', [16, 15, 14]), ('fm_nbfc', 'NBFC', [2, 1, 1]),
    ('fm_psu', 'Public-sector banks', [34, 36, 33]), ('fm_pvt', 'Private-sector banks', [26, 22, 25])]:
    r = sp.row(key, lab)
    for c, v in zip(['B', 'C', 'D'], pc(vals)):
        sp.pending.append((r, c, v, PCT, False))
sp.r += 1
sp.header(['Mar-25', 'Mar-26', 'Sep-26'], ['B', 'C', 'D'])
for i, (lab, vals) in enumerate([
        ('Gujarat', [28.9, 28.5, 28.6]), ('Maharashtra', [13.9, 15.0, 15.4]), ('Madhya Pradesh', [8.2, 10.3, 11.2]),
        ('Tamil Nadu', [13.0, 10.9, 10.0]), ('Telangana', [8.5, 8.0, 7.6]), ('Rajasthan', [6.2, 6.5, 6.8]),
        ('Uttar Pradesh & Uttarakhand', [6.5, 6.2, 6.2]), ('Karnataka', [6.3, 6.0, 5.9]),
        ('Andhra Pradesh', [5.5, 5.5, 5.3]), ('Chhattisgarh', [2.1, 2.2, 2.1]), ('Haryana & NCR', [0.9, 0.9, 0.9])]):
    r = sp.row(f'st{i}', lab)
    for c, v in zip(['B', 'C', 'D'], pc(vals)):
        sp.pending.append((r, c, v, PCT, False))
sp.note('Gujarat is the key concentration (~29% of gross loan assets). Management attributes the FY25-26 softness in Tamil '
        'Nadu to team gaps and tariff-hit employers; Tamil Nadu disbursements returned to growth (+12%) in Q2FY27.')

###############################################################################
# Asset Quality
###############################################################################
aq = Sheet('AQ', 'ASSET QUALITY & PROVISIONING (Rs Cr)')
aq.note('Stage-wise gross carrying amount and ECL from the AR loan notes (home, LAP, commercial and construction finance '
        'summed). 90+ dpd Stage 3 = GNPA. FY27E-30E: GNPA %, Stage-3 PCR and total ECL cover are inputs.')
aq.header(k='FY22A memo')
aq.section('1. GNPA / NNPA / Coverage')
aq.row('gross', 'Gross on-book loans', hf='=[s1g]+[s2g]+[s3g]', kf='=[s1g]+[s2g]+[s3g]', e='=[DA!gross]')
aq.row('gnpa_p', 'Gross Stage 3 / GNPA (%, of gross loans)', hf='=[gnpa]/[gross]', kf='=[gnpa]/[gross]',
       e=pc([1.70, 1.70, 1.70, 1.70]), fmt=PCT, bold=True, shade=True)
aq.row('gnpa', 'Gross Stage 3 / GNPA (Rs Cr)', hf='=[s3g]', kf='=[s3g]', e='=[gnpa_p]*[gross]')
aq.row('pcr', 'Stage-3 provision coverage (Stage-3 ECL / Gross Stage 3)', hf='=[ecl3]/[gnpa]', kf='=[ecl3]/[gnpa]',
       e=pc([23.8, 24.5, 25.0, 25.5]), fmt=PCT)
aq.row('ecl3', 'Stage-3 ECL (Rs Cr)', hf='=[s3p]', kf='=[s3p]', e='=[pcr]*[gnpa]')
aq.row('nnpa', 'Net Stage 3 / NNPA (Rs Cr)', f='=[gnpa]-[ecl3]', kf='=[gnpa]-[ecl3]')
aq.row('nnpa_p', 'NNPA (%, of net loans)', f='=[nnpa]/[BS!loans]', kf='=[nnpa]/[BS!loans]', fmt=PCT, bold=True)
aq.row('ecl_cov', 'Total ECL on loans / gross loans (%)', hf='=([s1p]+[s2p]+[s3p])/[gross]',
       kf='=([s1p]+[s2p]+[s3p])/[gross]', e=pc([0.79, 0.79, 0.79, 0.79]), fmt=PCT)
aq.row('ecl_tot', 'Total ECL allowance on loans (Rs Cr)', f='=[ecl_cov]*[gross]', kf='=[ecl_cov]*[gross]')
aq.row('tpcr', 'Total provision cover incl. commitments & overlays / Gross Stage 3',
       f='=([ecl_tot]+[ecl_com])/[gnpa]', kf='=([ecl_tot]+[ecl_com])/[gnpa]', fmt=PCT)
aq.row('nnpa_nw', 'Net Stage 3 / Net worth (%)', f='=[nnpa]/[BS!nw]', fmt=PCT)

aq.section('2. Credit Cost', years=True, k='FY22A memo')
aq.row('cc_amt', 'Impairment charge (P&L)', f='=[PL!imp]', kf='=[PL!imp]')
aq.row('wo', 'of which: write-offs on loans, net (P&L note)', h=[None, None, cr(155.06), cr(329.36)])
aq.row('cc_l', 'Credit cost / average gross loans (%)', f='=[PL!cc]', fmt=PCT)
aq.row('cc_a', 'Credit cost / average total assets (%) - company basis', f='=[PL!cca]', fmt=PCT)
aq.row('dpd1', '1+ dpd (% of principal outstanding)', h=pc([4.0, 4.2, 4.5, 4.7]), k=pc(5.3), fmt=PCT)
aq.row('dpd30', '30+ dpd (% of principal outstanding)', h=pc([2.7, 2.8, 3.0, 3.2]), k=pc(3.7), fmt=PCT)

aq.section('3. Ind-AS Stage 1 / 2 / 3 (gross carrying and ECL, Rs Cr)', years=True, k='FY22A memo')
aq.row('s1g', 'Stage 1 - gross', h=cr([58788.71, 79719.68, 103971.81, 128011.57]), k=cr(41789.89))
aq.row('s2g', 'Stage 2 - gross', h=cr([758.61, 1013.15, 1528.18, 1960.41]), k=cr(710.04))
aq.row('s3g', 'Stage 3 - gross', h=cr([973.90, 1393.40, 1807.99, 2404.27]), k=cr(1015.23))
aq.row('s1p', 'Stage 1 - ECL', h=cr([147.02, 182.47, 213.91, 262.94]), k=cr(121.62))
aq.row('s2p', 'Stage 2 - ECL', h=cr([86.50, 94.95, 151.69, 211.91]), k=cr(92.37))
aq.row('s3p', 'Stage 3 - ECL', h=cr([330.70, 414.43, 455.38, 575.27]), k=cr(252.51))
aq.row('ecl_com', 'ECL on undrawn loan commitments', h=cr([15.12, 16.94, 21.70, 30.38]), k=cr(11.28),
       e=[3.9, 4.8, 5.8, 7.0])
aq.row('s1c', 'Stage 1 coverage (%)', hf='=[s1p]/[s1g]', kf='=[s1p]/[s1g]', fmt=PCT)
aq.row('s2c', 'Stage 2 coverage (%)', hf='=[s2p]/[s2g]', kf='=[s2p]/[s2g]', fmt=PCT)
aq.row('s2s', 'Stage 2 share of gross loans (%)', hf='=[s2g]/[gross]', kf='=[s2g]/[gross]', fmt=PCT)
aq.row('chk_net', 'Check: gross - ECL - balance-sheet net loans (rounding only)', hf='=ROUND([gross]-[ecl_tot]-[BS!loans],1)',
       kf='=ROUND([gross]-[ecl_tot]-[BS!loans],1)')

aq.section('4. NPA Movement (RBI disclosure, Rs Cr)', years=True, k='FY22A memo')
aq.row('m_open', 'Gross NPA - opening', h=cr([1015.23, 973.90, 1393.40, 1807.99]), k=cr(621.66))
aq.row('m_add', 'Additions', h=cr([602.97, 1042.32, 1283.82, 1766.14]), k=cr(795.66))
aq.row('m_red', 'Reductions (recoveries, upgrades, write-offs)', h=cr([644.30, 622.82, 869.23, 1169.86]), k=cr(402.09))
aq.row('m_close', 'Gross NPA - closing', f='=[m_open]+[m_add]-[m_red]', kf='=[m_open]+[m_add]-[m_red]', bold=True)
aq.row('m_slip', 'Gross additions / opening gross loans (%)', f='=0', fmt=PCT)
aq.pending = [(r, c, ('=[m_add]/[gross@p]' if r == aq.rows['m_slip'] else v), fm, b)
              for r, c, v, fm, b in aq.pending if not (r == aq.rows['m_slip'] and c in E)]
aq.pending = [x for x in aq.pending if not (x[0] == aq.rows['m_close'] and x[1] in E)]
aq.note('NHB reported no divergence in asset classification or provisioning for FY25A/FY26A. From Dec-21 an NPA account is '
        'upgraded only on full clearance of arrears (RBI 12-Nov-21 circular), which lifts the FY22A ratios. Stage-3 coverage '
        'is structurally low (~23-34%) because loans are mortgage-secured (LTV ~55% at origination); the company holds '
        'management overlays that take total cover to ~45% of Stage 3. Guidance: GNPA ~1.7%, credit cost ~40 bps.')

###############################################################################
# Capital Adequacy
###############################################################################
ca = Sheet('CA', 'CAPITAL ADEQUACY - RBI HFC DIRECTIONS (Rs Cr)')
ca.note('Historical Tier I, Tier II and risk-weighted assets are disclosed in rupee terms (AR analytical-ratios note: AR2026 '
        'FY26A, AR2025 FY25A, AR2024 FY24A, AR2023 FY23A, AR2022 FY22A). FY27E-30E: Tier I = net worth x Tier I / net worth '
        'ratio; RWA = total assets x risk density.')
ca.header(k='FY22A memo')
ca.section('1. Capital Base')
ca.row('t1', 'Tier I capital', h=cr([18065.00, 21071.68, 22028.96, 39194.97]), k=cr(15674.11), e='=[t1_nw]*[BS!nw]', bold=True)
ca.row('t1_nw', 'Tier I / accounting net worth (x)', hf='=[t1]/[BS!nw]', kf='=[t1]/[BS!nw]', e=[0.895, 0.897, 0.900, 0.903], fmt=XR)
ca.row('t2', 'Tier II capital', h=cr([180.27, 216.88, 251.88, 311.14]), k=cr(151.66), e='=[t2@p]+[t2_inc]')
ca.row('t2_inc', 'Tier II increment (standard-asset provisions)', e=[8.0, 9.0, 11.0, 13.0])
ca.row('tc', 'Total capital', f='=[t1]+[t2]', kf='=[t1]+[t2]', bold=True)
ca.section('2. Risk-Weighted Assets', years=True, k='FY22A memo')
ca.row('ta', 'Total assets', f='=[BS!ta]', kf='=[BS!ta]')
ca.row('dens', 'Risk density: RWA / total assets (%)', hf='=[rwa]/[ta]', kf='=[rwa]/[ta]', e=pc([62.0, 63.0, 64.0, 65.0]), fmt=PCT)
ca.row('rwa', 'Risk-weighted assets', h=cr([36946.99, 53921.59, 67847.18, 89542.10]), k=cr(27002.99), e='=[dens]*[ta]', bold=True)
ca.row('rwa_g', 'RWA growth (%)', f='=[rwa]/[rwa@p]-1', fmt=PCT)
ca.section('3. Ratios', years=True, k='FY22A memo')
ca.row('t1r', 'Tier I (%)', f='=[t1]/[rwa]', kf='=[t1]/[rwa]', fmt=PCT)
ca.row('t2r', 'Tier II (%)', f='=[t2]/[rwa]', kf='=[t2]/[rwa]', fmt=PCT)
ca.row('crar', 'CRAR - total capital adequacy (%)', f='=[t1r]+[t2r]', kf='=[t1r]+[t2r]', fmt=PCT, bold=True, shade=True)
ca.row('crar_rep', 'CRAR as reported', h=pc([49.38, 39.48, 32.84, 44.12]), k=pc(58.61), fmt=PCT)
ca.row('crar_min', 'Regulatory minimum CRAR', f='=0.15', fmt=PCT)
ca.row('lev', 'Leverage: total assets / net worth (x)', f='=[ta]/[BS!nw]', kf='=[ta]/[BS!nw]', fmt=XR)
ca.row('de', 'Debt / equity (x)', f='=[BS!borr_tot]/[BS!nw]', kf='=[BS!borr_tot]/[BS!nw]', fmt=XR)
ca.note('FY24A CRAR as first reported was 39.48%; AR2025 restates the comparative to 38.63% (Tier I 38.23%) - the originally '
        'reported rupee build is retained here. FY25A CRAR 32.84% was rebuilt by the Apr-2025 QIP (Rs 1,250 Cr, 1.29 Cr shares '
        'at Rs 970). Sep-26 CRAR 39.8% (Tier I 39.4%). Risk density rose to ~59% in FY26A and ~62% implied at Sep-26. CRAR '
        'stays far above the 15% minimum through FY30E: no capital raise is modelled.')

###############################################################################
# Quarterly (formula-driven, Rs Cr; inputs typed as =Rs mn/10)
###############################################################################
qt = Sheet('QT', 'QUARTERLY TREND - Q1FY26 to Q2FY27 (Rs Cr)', width_a=64, col_w=12)
QX = ['H', 'I', 'J', 'K', 'L']
qt.ws['A2'] = ('Statutory P&L from the quarterly results filings; balance sheet, stage table and operating data from the investor '
               'presentations. Blue = typed input (Rs mn / 10); black = formula. n.d. = not disclosed.')
qt.ws['A2'].font = F('note')
qt.r = 3
qt.header(QL + ['QoQ', 'YoY', 'H1FY26', 'H1FY27', 'H1 YoY'], QC + QX, first='Rs Cr unless stated')
qt.ws.freeze_panes = 'B4'
QFLOW = []       # rows that get QoQ / YoY / H1 columns


def qin(key, label, vals, mn=True, fmt=NUM, bold=False, shade=False, change=None, h1=None):
    """change: 'g' growth, 'bp' basis-point change, None; h1: 'sum' | 'last' | None."""
    r = qt.row(key, label, fmt=fmt, bold=bold, shade=shade)
    for c, v in zip(QC, vals):
        if v is None:
            qt.ws[f'{c}{r}'] = 'n.d.'
            qt.ws[f'{c}{r}'].font = F('note')
            qt.ws[f'{c}{r}'].alignment = Alignment(horizontal='right')
            continue
        qt.pending.append((r, c, (f'={v}/10' if mn else v), fmt, bold))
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


qsec('1. Statement of Profit & Loss (statutory)')
qin('int_tl', 'Interest income on term loans', [3672.2, 3885.6, 4055.7, 4120.8, 4392.5, 4699.1], change='g', h1='sum')
qf('int_oth', 'Other interest income (deposits, investments, interest-strip unwind)', '=[int_inc]-[int_tl]', change='g', h1='sum')
qin('int_inc', 'Total interest income', [3943.79, 4091.05, 4288.03, 4317.32, 4619.67, 4912.71], bold=True, change='g', h1='sum')
qin('fee', 'Fees & commission income', [192.55, 213.24, 201.15, 220.46, 234.21, 262.30], change='g', h1='sum')
qin('fv', 'Net gain on fair value changes', [138.81, 204.80, 51.88, 97.88, 141.14, 121.22], change='g', h1='sum')
qin('da', 'Net gain on derecognition (direct assignment)', [247.08, 249.52, 266.77, 358.22, 364.86, 350.49], change='g', h1='sum')
qin('oop', 'Other operating income', [13.91, 14.59, 14.62, 20.22, 20.23, 23.21], change='g', h1='sum')
qf('rev', 'Revenue from operations', '=[int_inc]+[fee]+[fv]+[da]+[oop]', bold=True, change='g', h1='sum')
qin('oi', 'Other income', [16.51, 17.27, 14.30, 33.25, 18.30, 0.49], change='g', h1='sum')
qf('ti', 'Total income', '=[rev]+[oi]', bold=True, shade=True, change='g', h1='sum')
qin('fc', 'Finance costs', [2002.82, 2026.23, 1940.96, 1953.21, 2084.46, 2246.14], change='g', h1='sum')
qin('imp', 'Impairment on financial instruments', [116.80, 152.43, 141.70, 157.85, 158.98, 154.09], change='g', h1='sum')
qin('emp', 'Employee benefits expense', [603.65, 598.52, 635.64, 649.21, 762.32, 710.57], change='g', h1='sum')
qin('dep', 'Depreciation & amortisation', [43.85, 45.37, 48.81, 50.99, 53.04, 56.55], change='g', h1='sum')
qin('oe', 'Other expenses', [220.56, 235.58, 241.31, 284.19, 263.26, 280.96], change='g', h1='sum')
qf('texp', 'Total expenses', '=[fc]+[imp]+[emp]+[dep]+[oe]', bold=True, change='g', h1='sum')
qf('pbt', 'Profit before tax', '=[ti]-[texp]', bold=True, shade=True, change='g', h1='sum')
qin('tax_c', 'Current tax', [381.02, 406.89, 422.39, 453.01, 500.29, 480.84], h1='sum')
qin('tax_d', 'Deferred tax', [-4.96, 6.98, 3.94, 4.44, -22.45, 39.35], h1='sum')
qf('tax', 'Total tax expense', '=[tax_c]+[tax_d]', change='g', h1='sum')
qf('pat', 'Profit after tax', '=[pbt]-[tax]', bold=True, shade=True, change='g', h1='sum')
qin('pat_rep', 'PAT as reported', [1188.91, 1318.47, 1402.00, 1494.45, 1598.51, 1701.92], h1='sum')
qf('chk_pat', 'CHECK: computed PAT - reported', '=ROUND([pat]-[pat_rep],2)', h1='sum')
qin('oci', 'Other comprehensive income', [-9.69, 12.02, -9.41, 0.21, 61.36, 15.26], h1='sum')
qf('tci', 'Total comprehensive income', '=[pat]+[oci]', change='g', h1='sum')
qin('eps', 'EPS - basic (Rs, not annualised)', [11.69, 12.76, 13.52, 14.35, 15.31, 16.28], mn=False, change='g', h1='sum')
qin('eps_d', 'EPS - diluted (Rs, not annualised)', [11.48, 12.53, 13.34, 14.22, 15.19, 16.13], mn=False, change='g', h1='sum')

qsec('2. Operating Profit Build (statutory and company bases)')
qf('nii', 'NII (total interest income - finance costs)', '=[int_inc]-[fc]', bold=True, shade=True, change='g', h1='sum')
qf('nonint', 'Non-interest & other income', '=[fee]+[fv]+[da]+[oop]+[oi]', change='g', h1='sum')
qf('nti', 'Net total income', '=[nii]+[nonint]', bold=True, change='g', h1='sum')
qf('opex', 'Operating expenses (employee + D&A + other)', '=[emp]+[dep]+[oe]', change='g', h1='sum')
qf('ppop', 'Pre-provision operating profit', '=[nti]-[opex]', bold=True, shade=True, change='g', h1='sum')
qf('core_ppop', 'Core PPOP (ex assignment gain and fair-value gain)', '=[ppop]-[da]-[fv]', change='g', h1='sum')
qin('co_ie', 'Company: interest expense (ex lease interest)', [1996.7, 2019.9, 1934.1, 1945.6, 2077.1, 2238.3], change='g', h1='sum')
qf('co_nii', 'Company: NII (term-loan interest - interest expense)', '=[int_tl]-[co_ie]', bold=True, change='g', h1='sum')
qin('co_nti', 'Company: net total income', [2556.0, 2770.6, 2902.7, 3101.7, 3321.3, 3432.1], change='g', h1='sum')
qin('co_opex', 'Company: operating expenses (incl. lease interest)', [874.2, 885.8, 932.7, 991.9, 1086.0, 1055.9], change='g', h1='sum')
qf('co_ppop', 'Company: PPOP', '=[co_nti]-[co_opex]', change='g', h1='sum')
qf('co_chk', 'CHECK: company PPOP - credit cost - PBT (rounding)', '=ROUND([co_ppop]-[imp]-[pbt],0)', h1='sum')

qsec('3. Mix, Margins & Efficiency (computed)')
qf('da_ti', 'Assignment gain / total income', '=[da]/[ti]', fmt=PCT, change='bp')
qf('da_pbt', 'Assignment gain / PBT', '=[da]/[pbt]', fmt=PCT, change='bp')
qf('nonint_nti', 'Non-interest income / net total income', '=[nonint]/[nti]', fmt=PCT, change='bp')
qf('cti', 'Cost to income (statutory)', '=[opex]/[nti]', fmt=PCT, change='bp')
qf('etr', 'Effective tax rate', '=[tax]/[pbt]', fmt=PCT, change='bp')
qf('pat_m', 'PAT margin (PAT / total income)', '=[pat]/[ti]', fmt=PCT, change='bp')
qf('yl', 'Computed yield on average net loans (annualised)', '=[int_tl]*4/AVERAGE([loans@p],[loans])', fmt=PCT, change='bp', cols=QC[1:])
qf('cb', 'Computed cost of borrowings (annualised)', '=[fc]*4/AVERAGE([bt@p],[bt])', fmt=PCT, change='bp', cols=QC[1:])
qf('sprd', 'Computed spread', '=[yl]-[cb]', fmt=PCT, change='bp', cols=QC[1:])
qf('nim', 'NII / average total assets (annualised)', '=[nii]*4/AVERAGE([ta@p],[ta])', fmt=PCT, change='bp', cols=QC[1:])
qf('opa', 'Opex / average total assets (annualised)', '=[opex]*4/AVERAGE([ta@p],[ta])', fmt=PCT, change='bp', cols=QC[1:])
qf('cc_a', 'Credit cost / average total assets (annualised)', '=[imp]*4/AVERAGE([ta@p],[ta])', fmt=PCT, change='bp', cols=QC[1:])
qf('cc_l', 'Credit cost / average gross loans (annualised)', '=[imp]*4/AVERAGE([gross@p],[gross])', fmt=PCT, change='bp', cols=QC[1:])
qf('roa', 'RoA (annualised, computed)', '=[pat]*4/AVERAGE([ta@p],[ta])', fmt=PCT, bold=True, change='bp', cols=QC[1:])
qf('roe', 'RoE (annualised, computed)', '=[pat]*4/AVERAGE([nw@p],[nw])', fmt=PCT, bold=True, change='bp', cols=QC[1:])

qsec('4. Company-Reported Ratios')
for key, lab, vals in [
    ('r_yld', 'Portfolio yield (overall)', [13.4, 13.3, 13.3, 13.1, 13.0, 12.9]),
    ('r_yldx', 'Portfolio yield (ex co-lending)', [13.5, 13.4, 13.4, 13.2, 13.1, 13.0]),
    ('r_cob', 'Cost of borrowing (overall)', [8.4, 8.1, 8.1, 7.9, 7.8, 7.8]),
    ('r_cobx', 'Cost of borrowing (ex co-lending)', [8.4, 8.1, 8.0, 7.9, 7.8, 7.8]),
    ('r_spr', 'Spread (overall)', [5.0, 5.2, 5.2, 5.2, 5.2, 5.1]),
    ('r_sprx', 'Spread (ex co-lending)', [5.1, 5.3, 5.4, 5.3, 5.3, 5.2]),
    ('r_orig', 'Origination yield', [13.4, 13.3, 13.1, 13.0, 13.0, 13.0]),
    ('r_mcob', 'Marginal cost of borrowing', [8.5, 7.9, 7.7, 7.6, 7.6, 7.5]),
    ('r_cti', 'Cost to income', [34.2, 32.0, 32.1, 32.0, 32.7, 30.8]),
    ('r_opa', 'Opex to assets', [2.7, 2.6, 2.7, 2.7, 2.8, 2.6]),
    ('r_roa', 'Return on assets', [3.7, 3.8, 4.0, 4.1, 4.2, 4.2]),
    ('r_roe', 'Return on equity', [14.9, 13.4, 13.7, 14.0, 14.5, 14.9]),
    ('r_bt', 'Balance-transfer out rate (annualised)', [6.0, 7.6, 6.6, 6.4, 4.5, 4.4])]:
    qin(key, lab, pc(vals), mn=False, fmt=PCT, change='bp', bold=key in ('r_sprx', 'r_roe'))

qsec('5. Balance Sheet (quarter-end)')
qin('cash', 'Cash, cash equivalents & other bank balances', [17288.9, 13065.7, 13289.7, 8410.2, 8996.5, 11881.1], change='g', h1='last')
qin('inv', 'Investments', [4222.6, 4012.9, 2920.4, 8122.4, 2932.6, 6722.8], change='g', h1='last')
qin('loans', 'Loans (net)', [112505.2, 118061.0, 123494.7, 131326.1, 139856.0, 149190.9], bold=True, change='g', h1='last')
qin('ofa', 'Other financial assets', [1984.5, 2174.0, 2274.1, 3033.8, 3222.5, 3249.2], change='g', h1='last')
qin('ppe', 'Property, plant & equipment (incl. right-of-use)', [454.0, 466.3, 503.1, 541.3, 536.9, 560.2], change='g', h1='last')
qin('onfa', 'Other non-financial assets', [271.6, 331.6, 193.6, 231.6, 220.6, 244.0], change='g', h1='last')
qf('ta', 'Total assets', '=[cash]+[inv]+[loans]+[ofa]+[ppe]+[onfa]', bold=True, shade=True, change='g', h1='last')
qin('pay', 'Payables', [148.9, 159.2, 181.9, 164.0, 227.4, 222.1], h1='last')
qin('ds', 'Debt securities', [2785.2, 2843.8, 2230.4, 2274.4, 2232.6, 3785.6], change='g', h1='last')
qin('bo', 'Borrowings', [93958.9, 93682.4, 97026.2, 103626.1, 105945.6, 118675.5], change='g', h1='last')
qf('bt', 'Total borrowings', '=[ds]+[bo]', bold=True, change='g', h1='last')
qin('ofl', 'Other financial liabilities', [835.3, 955.5, 1061.6, 1340.9, 1527.3, 1702.6], h1='last')
qin('prov', 'Provisions', [98.0, 106.0, 141.9, 146.2, 202.9, 211.7], h1='last')
qin('dtl', 'Deferred tax liabilities', [15.6, 26.5, 27.3, 31.8, 30.0, 74.5], h1='last')
qin('onfl', 'Other non-financial liabilities', [333.8, 194.4, 202.8, 516.6, 772.1, 525.0], h1='last')
qin('nw', 'Net worth', [38551.1, 40143.7, 41803.5, 43565.4, 44827.2, 46651.2], bold=True, change='g', h1='last')
qf('tle', 'Total liabilities & equity', '=[pay]+[bt]+[ofl]+[prov]+[dtl]+[onfl]+[nw]', bold=True, shade=True, change='g', h1='last')
qf('chk_bs', 'CHECK: assets - liabilities & equity (rounding)', '=ROUND([ta]-[tle],0)', h1='last')
qf('lev', 'Leverage: total assets / net worth (x)', '=[ta]/[nw]', fmt=XR, h1='last')
qf('de', 'Debt / equity (x)', '=[bt]/[nw]', fmt=XR, h1='last')
qin('bvps', 'Book value per share (Rs)', [373.4, 387.6, 402.3, 417.6, 428.9, 446.2], mn=False, change='g', h1='last')

qsec('6. Business Volumes & Franchise')
qin('aum', 'Gross AUM', [134787, 141781, 149249, 158777, 169379, 180098], bold=True, shade=True, change='g', h1='last')
qin('disb', 'Disbursements', [12435, 12894, 13184, 15724, 16284, 17048], bold=True, change='g', h1='sum')
qf('off', 'Off-book AUM (AUM - on-book gross loans)', '=[aum]-[gross]', change='g', h1='last')
qf('off_p', 'Off-book share of AUM', '=[off]/[aum]', fmt=PCT, change='bp', h1='last')
qf('disb_aum', 'Disbursements / opening AUM (annualised)', '=[disb]*4/[aum@p]', fmt=PCT, change='bp', cols=QC[1:])
qf('runoff', 'Implied run-off, % of opening AUM (annualised)', '=([aum@p]+[disb]-[aum])*4/[aum@p]', fmt=PCT, change='bp', cols=QC[1:])
qin('dav', 'Direct-assignment transactions', [1839, 1754, 2149, 2642, 2853, 2809], change='g', h1='sum')
qin('clv', 'Co-lending transactions', [781, 966, 1009, 318, 460, 18], change='g', h1='sum')
qin('clb', 'Co-lending book (Rs Cr)', [None, None, None, None, 617, 593], mn=False, h1=None)
qf('da_yield', 'Assignment gain / assignment volume (upfront)', '=[da]/[dav]', fmt=PCT, change='bp', h1='sum')
qin('br', 'Physical branches', [158, 163, 165, 171, 175, 181], mn=False, fmt=NUM0, h1='last', change='g')
qin('dbr', 'Digital branches', [137, 137, 138, 138, 137, 136], mn=False, fmt=NUM0, h1='last')
qin('tp', 'Touchpoints', [362, 366, 368, 373, 373, 379], mn=False, fmt=NUM0, h1='last')
qin('hc', 'Employees', [1709, 1723, 1706, 1855, 1988, 2014], mn=False, fmt=NUM0, h1='last', change='g')
qf('aum_br', 'AUM per branch (Rs Cr)', '=[aum]/[br]', change='g', h1='last')

qsec('7. Portfolio Mix (% of AUM)')
for key, lab, vals in [
    ('m_hl', 'Home loans', [83, 83, 83, 83, 83, 84]), ('m_lap', 'Loan against property', [16, 16, 16, 16, 16, 15]),
    ('m_shop', 'Shop loans', [1, 1, 1, 1, 1, 1]), ('m_sal', 'Salaried', [68, 68, 68, 68, 68, 68]),
    ('m_ntc', 'New to credit', [14, 14, 13, 13, 12, 12])]:
    qin(key, lab, pc(vals), mn=False, fmt=PCT, change='bp')
qin('ats', 'Average ticket size (Rs lakh, ex co-lending)', [11.8, 11.8, 11.9, 12.0, 12.1, 12.3], mn=False, fmt=NUM1, change='g')
qin('bureau', 'Average credit bureau score', [747, 747, 747, 748, 749, 750], mn=False, fmt=NUM0)

qsec('8. Asset Quality - Ind-AS Stages (principal outstanding)')
qin('s1', 'Stage 1 - gross', [109468.3, 114605.8, 119934.0, 128106.4, 136431.3, 145611.5], change='g', h1='last')
qin('s2', 'Stage 2 - gross', [1830.1, 2071.1, 2014.6, 1865.6, 2021.1, 2135.5], change='g', h1='last')
qin('s3', 'Stage 3 - gross', [2081.7, 2297.4, 2550.7, 2404.3, 2496.3, 2619.8], bold=True, change='g', h1='last')
qf('gross', 'Gross loans (principal outstanding)', '=[s1]+[s2]+[s3]', bold=True, change='g', h1='last')
qin('e1', 'Stage 1 - ECL', [247.2, 249.3, 261.3, 279.3, 295.3, 321.8], change='g', h1='last')
qin('e2', 'Stage 2 - ECL', [168.8, 182.0, 182.8, 195.6, 212.2, 235.9], change='g', h1='last')
qin('e3', 'Stage 3 - ECL', [458.9, 482.1, 560.5, 575.3, 585.2, 618.3], change='g', h1='last')
qin('ec', 'Loan-commitment ECL', [22.8, 23.3, 24.7, 30.3, 37.4, 40.7], change='g', h1='last')
qf('ecl', 'Total ECL (incl. commitments)', '=[e1]+[e2]+[e3]+[ec]', bold=True, change='g', h1='last')
qf('gnpa_p', 'GNPA - Stage 3 / gross loans', '=[s3]/[gross]', fmt=PCT, bold=True, shade=True, change='bp', h1='last')
qf('nnpa_p', 'NNPA - net Stage 3 / net loans', '=([s3]-[e3])/([gross]-[e1]-[e2]-[e3])', fmt=PCT, bold=True, change='bp', h1='last')
qf('s2_p', 'Stage 2 / gross loans', '=[s2]/[gross]', fmt=PCT, change='bp', h1='last')
qf('pcr3', 'Stage-3 coverage (ECL)', '=[e3]/[s3]', fmt=PCT, change='bp', h1='last')
qf('tpcr', 'Total provision cover / Stage 3', '=[ecl]/[s3]', fmt=PCT, change='bp', h1='last')
qf('s1c', 'Stage 1 coverage', '=[e1]/[s1]', fmt=PCT, change='bp', h1='last')
qf('s2c', 'Stage 2 coverage', '=[e2]/[s2]', fmt=PCT, change='bp', h1='last')
qin('d1', '1+ dpd', pc([5.4, 5.5, 5.3, 4.7, 4.7, 4.7]), mn=False, fmt=PCT, change='bp', h1='last')
qin('d30', '30+ dpd', pc([3.5, 3.7, 3.7, 3.2, 3.2, 3.2]), mn=False, fmt=PCT, change='bp', h1='last')
qf('chk_loans', 'CHECK: gross - stage ECL - balance-sheet loans (rounding)', '=ROUND([gross]-[e1]-[e2]-[e3]-[loans],0)', h1='last')

qsec('9. Capital & Liquidity')
for key, lab, vals in [('crar', 'CRAR', [49.6, 48.4, 49.0, 44.1, 42.6, 39.8]), ('t1', 'Tier I', [49.2, 48.0, 48.6, 43.8, 42.2, 39.4]),
                       ('t2', 'Tier II', [0.4, 0.4, 0.4, 0.3, 0.4, 0.4])]:
    qin(key, lab, pc(vals), mn=False, fmt=PCT, change='bp', h1='last', bold=key == 'crar')
qin('liq', 'Liquidity buffer (unencumbered cash + undrawn sanctions)', [33789, 42802, 43570, 31258, 22724, 26661], change='g', h1='last')
qf('liq_ta', 'Liquidity buffer / total assets', '=[liq]/[ta]', fmt=PCT, change='bp', h1='last')

qsec('10. Funding Mix (% of total funding incl. off-book)')
qin('fund', 'Total funding incl. off-book (Rs Cr)', [118474, 119716, 124481, 132840, 137211, 152891], change='g', h1='last')
for key, lab, vals in [
    ('f_pvt', 'Private-sector banks', [24, 24, 23, 22, 22, 25]), ('f_psu', 'Public-sector banks', [36, 36, 35, 36, 35, 33]),
    ('f_nbfc', 'NBFC', [1, 1, 1, 1, 1, 1]), ('f_nhb', 'NHB refinance', [16, 15, 16, 15, 14, 14]),
    ('f_ncd', 'NCD', [2, 2, 2, 2, 2, 2]), ('f_ecb', 'ECB', [3, 2, 3, 4, 5, 5]),
    ('f_cl', 'Co-lending', [3, 4, 4, 5, 4, 4]), ('f_da', 'Direct assignment', [14, 15, 15, 16, 17, 16])]:
    qin(key, lab, pc(vals), mn=False, fmt=PCT, change='bp', h1='last')
qt.note('Q1FY26 company-basis interest, NTI and opex are FY26A less Q2-Q4FY26. Q3FY26 carried a one-off Rs 3.3 Cr gratuity '
        'provision (new labour codes). Mar-26 stage split in the presentation differs slightly from the audited note between '
        'Stage 1 and Stage 2 (Stage 3 and total tie). Funding-mix percentages are rounded and may not add to 100. Q1FY27 '
        'ESOP charge and campus hiring lifted employee cost.')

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
    if h1 == 'sum':
        if fmt == PCT:   # ratio on a flow basis
            key = [k for k, v in qt.rows.items() if v == r][0]
            if key == 'da_yield':
                put('J', f'=J{qt.rows["da"]}/J{qt.rows["dav"]}', PCT)
                put('K', f'=K{qt.rows["da"]}/K{qt.rows["dav"]}', PCT)
                put('L', f'=ROUND((K{r}-J{r})*10000,0)', '#,##0" bp";-#,##0" bp";"0 bp"')
        else:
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
rt = Sheet('RT', 'HOME FIRST FINANCE - RATIO ANALYSIS (STANDALONE)')
rt.ws['A3'] = 'CMP (Rs)'
rt.ws['A3'].font = F('x', True)
rt.ws['B3'] = EXISTING_CMP if EXISTING_CMP is not None else 1024
rt.ws['B3'].font = F('input', True)
rt.ws['B3'].number_format = NUM
rt.ws['C3'] = '<- manual: NSE close 24-Nov-2026 (Rs 1,023.80); update with a live quote'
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
mn('nonint', 'Non-interest & other income (incl. assignment gain)', 'PL!nonint')
mn('nti', 'Net total income', 'PL!nti', True)
mn('opex', 'Total operating expenditure', 'PL!opex')
mn('ppop', 'Pre-provisioning operating profit', 'PL!ppop', True)
mn('imp', 'Impairment (net)', 'PL!imp')
mn('pbt', 'Profit before tax', 'PL!pbt')
mn('tax', 'Tax', 'PL!tax')
mn('pat', 'Profit after tax', 'PL!pat', True)

rtsec('Balance Sheet (Rs Mn)')
mn('esc', 'Equity capital', 'BS!esc')
mn('oeq', 'Reserves & other equity', 'BS!oth_eq')
mn('nw', 'Net worth', 'BS!nw', True)
mn('borr', 'Total borrowings', 'BS!borr_tot')
mn('othl', 'Other liabilities & provisions', 'BS!oth_l')
mn('tl', 'Total liabilities & equity', 'BS!tl', True)
mn('loans', 'Advances (net)', 'BS!loans')
mn('inv', 'Investments', 'BS!inv')
mn('fa', 'Fixed assets', 'BS!fa')
mn('otha', 'Other assets', 'BS!oth_a')
mn('cash', 'Cash & bank balances', 'BS!cash')
mn('ta', 'Total assets', 'BS!ta', True)
mn('aum', 'Memo: Gross AUM', 'DA!aum', True)
mn('disb', 'Memo: Disbursements', 'DA!disb')

rtsec('Growth Matrix (%, YoY)')
for key, label in [('int', 'Interest income'), ('fc', 'Finance costs'), ('nii', 'Net interest income'),
                   ('nonint', 'Non-interest income'), ('nti', 'Net total income'), ('opex', 'Operating expenditure'),
                   ('ppop', 'PPOP'), ('imp', 'Impairment'), ('pbt', 'PBT'), ('pat', 'PAT'), ('nw', 'Net worth'),
                   ('borr', 'Borrowings'), ('loans', 'Advances'), ('ta', 'Total assets'), ('aum', 'Gross AUM'),
                   ('disb', 'Disbursements')]:
    rt.row('g_' + key, label + ' growth', f=G(key), fmt=PCT)

rtsec('Asset Quality')
rt.row('gnpa', 'Gross Stage 3 / GNPA (%)', f='=[AQ!gnpa_p]', kf='=[AQ!gnpa_p]', fmt=PCT)
rt.row('nnpa', 'Net Stage 3 / NNPA (%)', f='=[AQ!nnpa_p]', kf='=[AQ!nnpa_p]', fmt=PCT)
rt.row('pcr', 'Stage-3 provision coverage (%)', f='=[AQ!pcr]', kf='=[AQ!pcr]', fmt=PCT)
rt.row('ecl3', 'Stage-3 ECL (Rs Mn)', f='=[AQ!ecl3]*10', kf='=[AQ!ecl3]*10')
rt.row('cc', 'Credit cost (%, of average gross loans)', f='=[PL!cc]', fmt=PCT)
rt.row('cca', 'Credit cost (%, of average total assets)', f='=[PL!cca]', fmt=PCT)

rtsec('Yields, Costs & Margins')
rt.row('yld', 'Yield on average net loans (%, term-loan interest)', f='=[SP!yld]', fmt=PCT)
rt.row('cof', 'Cost of borrowings (%, finance costs / average borrowings)', f='=[SP!cof]', fmt=PCT)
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
rt.row('dashare', 'Assignment gain / PBT (%)', f='=[PL!da]/[PL!pbt]', fmt=PCT)
rt.row('de', 'Debt-equity (x)', f='=[borr]/[nw]', kf='=[borr]/[nw]', fmt=XR)
rt.row('lev', 'Leverage: total assets / net worth (x)', f='=[ta]/[nw]', kf='=[ta]/[nw]', fmt=XR)
rt.row('crar', 'CRAR (%)', f='=[CA!crar]', kf='=[CA!crar]', fmt=PCT)
rt.row('t1', 'Tier I (%)', f='=[CA!t1r]', kf='=[CA!t1r]', fmt=PCT)
rt.row('dens', 'RWA / total assets (%)', f='=[CA!dens]', kf='=[CA!dens]', fmt=PCT)

rtsec('Valuation Table')
rt.row('v_pat', 'Net profit (Rs Mn)', f='=[pat]', bold=True)
rt.row('v_sh', 'Shares in issue (Mn, FV Rs 2)', f='=[BS!shares]*10', kf='=[BS!shares]*10')
rt.row('v_eps', 'EPS (Rs)', f='=[PL!eps]', bold=True)
rt.row('v_epsg', 'EPS growth (%)', f='=IFERROR([v_eps]/[PL!eps@p]-1,"n/m")', fmt=PCT)
rt.row('v_pe', 'P/E (x)', f='=IF(ISNUMBER($B$3),$B$3/[v_eps],"n.m.")', fmt=XR)
rt.row('v_bv', 'Book value per share (Rs)', f='=[nw]/[v_sh]', kf='=[nw]/[v_sh]')
rt.row('v_pbv', 'P/BV (x)', f='=IF(ISNUMBER($B$3),$B$3/[v_bv],"n.m.")', fmt=XR)
rt.row('v_abv', 'Adjusted BV per share (Rs) = (net worth - net Stage 3) / shares', f='=([nw]-[AQ!nnpa]*10)/[v_sh]',
       kf='=([nw]-[AQ!nnpa]*10)/[v_sh]')
rt.row('v_pabv', 'P/ABV (x)', f='=IF(ISNUMBER($B$3),$B$3/[v_abv],"n.m.")', fmt=XR)
rt.row('v_roaa', 'RoAA (%)', f='=[pat]/AVERAGE([ta@p],[ta])', fmt=PCT, bold=True, shade=True)
rt.row('v_roae', 'RoAE (%)', f='=[pat]/AVERAGE([nw@p],[nw])', fmt=PCT, bold=True, shade=True)
rt.row('v_dps', 'Dividend per share (Rs)', f='=[PL!dps]')
rt.row('v_dy', 'Dividend yield (%)', f='=IF(ISNUMBER($B$3),[v_dps]/$B$3,"n.m.")', fmt=PCT)
rt.note('EPS: reported basic on weighted-average shares for actuals; PAT / period-end shares for forecasts. FY26A RoAE '
        '(15.7%) is diluted by the Apr-2025 QIP; the company quotes a pre-money RoE of 16.8%.')

rtsec('Du Pont Decomposition (% of average total assets)')


def dp(key, label, src, bold=False):
    rt.row(key, label, f=f'=[{src}]/AVERAGE([ta@p],[ta])', fmt=PCT, bold=bold)


dp('d_int', 'Interest income', 'int')
dp('d_fc', 'Less: finance costs', 'fc')
rt.row('d_nii', 'Net interest margin', f='=[d_int]-[d_fc]', fmt=PCT)
dp('d_oth', 'Add: non-interest & other income', 'nonint')
dp('d_opex', 'Less: operating expenses', 'opex')
dp('d_imp', 'Less: credit cost', 'imp')
rt.row('d_pbt', 'PBT margin', f='=[d_nii]+[d_oth]-[d_opex]-[d_imp]', fmt=PCT)
dp('d_tax', 'Less: tax', 'tax')
rt.row('d_roa', 'RoAA', f='=[d_pbt]-[d_tax]', fmt=PCT, bold=True)
rt.row('d_lev', 'Equity multiplier (average assets / average net worth)',
       f='=AVERAGE([ta@p],[ta])/AVERAGE([nw@p],[nw])', fmt=XR)
rt.row('d_roe', 'RoAE = RoAA x multiplier', f='=[d_roa]*[d_lev]', fmt=PCT, bold=True, shade=True)

###############################################################################
# Executive Summary
###############################################################################
es = Sheet('ES', 'HOME FIRST FINANCE COMPANY INDIA LTD - FINANCIAL MODEL - EXECUTIVE SUMMARY')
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
es.note('Affordable housing finance company (NSE: HOMEFIRST / BSE: 543259). Standalone Ind-AS model, Rs Crore (Ratios tab Rs '
        'Mn). FY23A-FY26A audited; FY27E-FY30E rebased to H1FY27 actuals and the Q2FY27 earnings-call guidance '
        '(28-Oct-2026). Sources are listed in HOMEFIRST_Financial_Data_Extract.md.')
es.section('1. Company Snapshot')
textrow('Business', 'Technology-led affordable home-loan lender to first-time buyers: 181 physical branches, 379 touchpoints, '
        '144 districts in 13 states/UTs (Sep-26). 84% home loans, 15% loan against property; 68% salaried; average ticket '
        'size Rs 12.3 lakh; ~56% of AUM to EWS/LIG borrowers. One reportable segment, no subsidiary.')
textrow('Scale & growth', 'AUM Rs 15,878 Cr at Mar-26 (+24.9%; FY22A-26A CAGR ~31%) and Rs 18,010 Cr at Sep-26 (+27.0%). '
        'Disbursements Rs 5,424 Cr in FY26A and a record Rs 1,705 Cr in Q2FY27 (+32.2%). Gujarat (~29%) and Maharashtra '
        '(~15%) are the largest states.')
textrow('Profitability', 'FY26A PAT Rs 540.4 Cr (+41.4%), RoA 3.9%, RoE 15.7% (diluted by the QIP), cost-to-income 32.5%. '
        'H1FY27 PAT Rs 330.0 Cr (+31.6%); Q2FY27 RoA 4.2%, RoE 14.9%, spread ex co-lending 5.2%, cost-to-income 30.8%.')
textrow('Asset quality', 'GNPA 1.8% at Mar-26 and 1.7% at Sep-26; Stage-3 ECL coverage ~24% (about 46% including '
        'management overlays and stage 1/2 provisions); 30+ dpd 3.2%; credit cost ~40 bps of assets.')
textrow('Capital & funding', 'CRAR 44.1% at Mar-26 and 39.8% at Sep-26 after the Apr-25 Rs 1,250 Cr QIP. 33 lenders; banks ~58%, '
        'NHB 14%, assignment + co-lending ~20% of total funding; no commercial paper. Rated AA (Stable) by ICRA, CARE and '
        'India Ratings (upgraded in FY26).')
textrow('Ownership & management', 'Promoters True North Fund V LLP (4.7%) and Aether (Mauritius), GIC (2.3%) - ~7% at Mar-26; '
        'otherwise institutionally held. MD & CEO Manoj Viswanathan (term to Jul-2028); Rinkoo Somani CFO from 27-Oct-26.')

es.section('2. Management Guidance (Q2FY27 call)')
textrow('Growth', '~25% AUM growth; about Rs 20,000 Cr by Mar-27, with 1-2% upside in tailwinds. 20-25 branches a year.')
textrow('Margins & cost', 'Spread 5.0-5.25% on a fully floating book. Opex/assets ~2.6% in FY27 and ~10 bps lower every year.')
textrow('Credit', 'GNPA ~1.7%, credit cost ~40 bps.')
textrow('Returns', 'Exit RoE of 15% in Q4FY27 (management sees upside) and 16% in Q4FY28.')
textrow('Regulatory watch', 'Draft insurance-distribution circular: ~35 bps RoA impact, ~10 bps expected back via an IRDAI '
        'concession, ~20 bps to be recovered through more LAP, assignment and pricing.')

es.section("3. Model Output (live-linked)", years=True, k='FY22A memo')


def out(key, label, src, fmt=NUM, bold=False):
    es.row(key, label, f=f'=[{src}]', fmt=fmt, bold=bold)


out('aum', 'Gross AUM (Rs Cr)', 'DA!aum', NUM0, True)
out('aumg', 'AUM growth', 'DA!aum_g', PCT)
out('disb', 'Disbursements (Rs Cr)', 'DA!disb', NUM0)
out('loans', 'Net loans (Rs Cr)', 'BS!loans', NUM0)
out('nii', 'Net interest income (Rs Cr)', 'PL!nii')
out('nti', 'Net total income (Rs Cr)', 'PL!nti')
out('ppop', 'PPOP (Rs Cr)', 'PL!ppop')
out('pat', 'PAT (Rs Cr)', 'PL!pat', NUM, True)
out('patg', 'PAT growth', 'PL!pat_g', PCT)
out('nw', 'Net worth (Rs Cr)', 'BS!nw', NUM0)
out('spr', 'Spread (model basis)', 'SP!spread_m', PCT)
out('cti', 'Cost to income', 'PL!cti', PCT)
out('opa', 'Opex / average assets', 'PL!opa', PCT)
out('cca', 'Credit cost / average assets', 'PL!cca', PCT)
out('gnpa', 'GNPA', 'AQ!gnpa_p', PCT)
out('nnpa', 'NNPA', 'AQ!nnpa_p', PCT)
out('roa', 'RoAA', 'RT!v_roaa', PCT, True)
out('roe', 'RoAE', 'RT!v_roae', PCT, True)
out('crar', 'CRAR', 'CA!crar', PCT)
out('eps', 'EPS (Rs)', 'RT!v_eps', NUM, True)
out('bvps', 'Book value per share (Rs)', 'RT!v_bv')
out('pe', 'P/E at CMP (x)', 'RT!v_pe', XR)
out('pbv', 'P/BV at CMP (x)', 'RT!v_pbv', XR)
es.row('chk', 'Balance-sheet CHECK (0 = ties)', f='=[BS!chk]')

es.section('4. Key Judgements & Risks')
textrow('Insurance commission', 'Largest swing factor from FY28E: commission was Rs 70 Cr in FY26A (~10% of PBT). The model cuts '
        'it 55% from FY28E and assumes partial recovery through assignment gains and +10 bps loan yield. FY28E RoAE therefore '
        'sits below the 16% exit target.')
textrow('Assignment income', 'Direct-assignment upfront gain is ~16% of PBT and depends on bank-partner demand; modelled +33% in '
        'FY27E (H1FY27 +44%), moderating to +17% by FY30E.')
textrow('Asset quality', 'GNPA held at 1.7% and credit cost at ~0.45% of gross loans. A 10 bps higher credit-cost rate moves FY28E '
        'PAT by roughly Rs 14-15 Cr.')
textrow('Leverage', 'Borrowings / net loans rises from 0.81x to ~0.87x; RoAE improves mainly through operating leverage and '
        'gearing, with CRAR still above 30% in FY30E. No equity raise.')

es.section('5. Tab Map')
for name, desc in [
    ('Ratios', 'Rs Mn P&L and balance sheet, growth, asset quality, margins, valuation (CMP in B3), Du Pont.'),
    ('Segment Profile', 'Portfolio mix, live yield and cost-of-funds builds, company operating ratios, funding and state mix.'),
    ('PL / BS', 'Audited FY23A-26A (FY22A memo) and FY27E-30E forecast with driver blocks; cash is the balancing item.'),
    ('Disbursement-AUM', 'AUM roll-forward, on-book / off-book split, disbursements, branches and productivity.'),
    ('Quarterly', 'Q1FY26-Q2FY27 in detail with QoQ, YoY, H1 comparison and check rows.'),
    ('Asset Quality', 'GNPA / NNPA / coverage, credit cost, stage table and NPA movement.'),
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
gm['A1'] = 'Home First - Q2FY27 management guidance mapped to model drivers'
gm['A1'].font = F('title')
heads = ['Parameter', 'Management guidance (Q2FY27 call, 28-Oct-2026)', 'Model driver (cell)', 'FY27E', 'FY28E',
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
    ('AUM growth', '~25%; Rs 20,000 Cr by Mar-27; 1-2% upside with tailwinds', ('DA', 'aum_g'), ('DA', 'aum_g'), PCT,
     'FY27E 26.5% (H1: +27%); FY28E 25%.'),
    ('Gross AUM (Rs Cr)', 'Rs 20,000 Cr by March 2027', ('DA', 'aum_g'), ('DA', 'aum'), NUM0, 'Output.'),
    ('Disbursements (Rs Cr)', 'Momentum to continue into the seasonally stronger H2', ('DA', 'disb_g'), ('DA', 'disb'), NUM0,
     'FY27E +27% (H1: +31.6%); FY28E +23%.'),
    ('Branch network', '20-25 branches a year; 10-15 more in H2FY27', ('DA', 'br_add'), ('DA', 'br'), NUM0, '+20 / +22.'),
    ('Portfolio yield', 'No PLR change yet; reprice when borrowing cost moves 10-15 bps', ('SP', 'yld'), ('SP', 'yld'), PCT,
     'FY28E +10 bps (pass-through and LAP headroom).'),
    ('Cost of borrowings', '25 bp repo = ~10 bp borrowing cost over 3-6 months', ('SP', 'r_oth'), ('SP', 'cof'), PCT,
     'FY28E carries ~20 bps transmission.'),
    ('Spread', 'Maintain 5.0-5.25%', ('SP', 'yld'), ('SP', 'spread_m'), PCT,
     'Model basis (term-loan yield on average net loans less finance cost, which ran ~0-20 bps above the company ex-co-lending '
     'spread in FY23A-26A). FY27E sits just above the band; FY28E onwards inside it.'),
    ('Opex / average assets', '~2.6% in FY27; ~10 bps lower each year', ('PL', 'a_opex'), ('PL', 'opa'), PCT,
     'Driver is opex / average net loans; output shown on the guided basis.'),
    ('Cost to income', 'Operating leverage (Q2FY27 30.8%)', ('PL', 'a_opex'), ('PL', 'cti'), PCT, 'Output.'),
    ('Insurance commission (Rs Cr)', '~35 bps RoA hit under the draft circular; ~10 bps back via IRDAI; ~20 bps to be made up',
     ('PL', 'ins_cut'), ('PL', 'fee_ins'), NUM,
     '55% haircut from FY28E; offsets via assignment growth (+28%) and +10 bps yield. Effective date and final rules not known.'),
    ('Assignment gain (Rs Cr)', 'Lever against the insurance impact', ('PL', 'a_dag'), ('PL', 'da'), NUM, '+33% / +28%.'),
    ('LAP share', '80% housing / 20% other guardrail; ~5% LAP headroom held in reserve', ('SP', 'yld'), None, None,
     'Not modelled as a separate book; reflected only in the +10 bp FY28E yield.'),
    ('Credit cost (of avg assets)', '~40 bps', ('PL', 'a_cc'), ('PL', 'cca'), PCT, 'Driver 0.45% / 0.44% of average gross loans.'),
    ('GNPA', 'Hold around 1.7%', ('AQ', 'gnpa_p'), ('AQ', 'gnpa_p'), PCT, 'Held at 1.70%.'),
    ('Stage-3 coverage', 'ECL recalibrated quarterly (Q2FY27 23.6%)', ('AQ', 'pcr'), ('AQ', 'pcr'), PCT, 'Gentle build.'),
    ('PAT (Rs Cr)', 'Not guided', None, ('PL', 'pat'), NUM, 'H1FY27A Rs 330 Cr.'),
    ('PAT growth', 'Not guided', None, ('PL', 'pat_g'), PCT, 'Output.'),
    ('RoAA', 'Q2FY27 4.2%', None, ('RT', 'v_roaa'), PCT, 'Output.'),
    ('RoAE', 'Exit 15% in Q4FY27, 16% in Q4FY28 (upside possible)', None, ('RT', 'v_roae'), PCT,
     'Model figure is a full-year average, so it sits below the exit-quarter target; FY28E also carries the insurance haircut.'),
    ('Leverage (assets / equity)', 'Gradual re-levering after the QIP', ('BS', 'a_lev'), ('CA', 'lev'), XR, 'Output.'),
    ('CRAR', 'Well capitalised (39.8% Sep-26); no raise discussed', ('CA', 'dens'), ('CA', 'crar'), PCT, 'No raise.'),
    ('Tax rate', 'Not guided', ('PL', 'a_etr'), ('PL', 'etr'), PCT, 'H1FY27A 23.2%.'),
    ('Dividend per share (Rs)', 'Not guided (FY26A Rs 5.20)', ('PL', 'a_payout'), ('PL', 'dps'), NUM, 'Payout 10% / 10.5%.'),
    ('Balance transfer-out', 'Expected in a 4-6% range (Q2FY27 4.4%)', None, None, None,
     'Qualitative; embedded in the run-off implied by AUM and disbursement drivers.'),
    ('Other watch items', 'RBI draft rules on loan re-pricing; drought exposure seen as negligible; CEO term to Jul-2028', None, None,
     None, 'Qualitative only.'),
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
    hdr_row = next(r for r in range(1, 12) if ws[f'B{r}'].value == 'FY23A')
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
