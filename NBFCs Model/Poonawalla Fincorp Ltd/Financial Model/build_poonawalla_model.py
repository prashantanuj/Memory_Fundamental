# -*- coding: utf-8 -*-
"""
Builds "Poonawalla Fincorp - Financial Model.xlsx"

House pattern (companion Home First / Aadhar Housing Finance / Aavas Financiers / Northern Arc models):
Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly,
Asset Quality, Capital Adequacy + the 'Q2FY27 Guidance Map' tab.

Poonawalla Fincorp Ltd (NSE POONAWALLA / BSE 524000) - NBFC, formerly Magma Fincorp,
single Ind AS 108 segment, standalone basis (housing subsidiary sold Jul-2023), FV Rs 2.
Reports in Rs CRORE; every tab is Rs Crore except 'Ratios' (Rs Mn).

FY23A-FY26A audited (FY22A opening memo in column K) + FY27E-FY30E forecast.
Forecast rebased to H1FY27 actuals and the Q2FY27 earnings-call guidance (09-Oct-2026).
Sources: POONAWALLA_Financial_Data_Extract.md (this folder).

The script rebuilds the whole workbook on every run; a CMP typed into Ratios!B3 is
carried forward.  Rows are addressed by KEY (not row number): formula templates use
[key] / [key@p] (previous column) / [SHEET!key] and are resolved after layout.
The last step recalculates and saves through a separate Excel instance (Windows,
pywin32) so that cached values exist.
"""
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
OUTFILE = os.path.join(HERE, "Poonawalla Fincorp - Financial Model.xlsx")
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




def G(key):
    return f'=IFERROR([{key}]/[{key}@p]-1,"n/m")'


def pavg(key):
    return f'AVERAGE([{key}@p],[{key}])'


###############################################################################
# PL
###############################################################################
pl = Sheet('PL', 'PROFIT & LOSS ACCOUNT - STANDALONE, IND-AS (Rs Cr)')
pl.note('Audited standalone Ind-AS, Rs crore as reported. FY25A (restated comparative) and FY26A from AR2026; FY24A from '
        'AR2025 / AR2024; FY23A (restated comparative) from AR2024; FY22A memo (col K, used for averages and growth) from '
        'AR2023. The housing subsidiary was sold in Jul-2023, so standalone is the continuing business. Revenue and expense '
        'lines are hard-coded audited figures; subtotals are formulas and tie to the reported PBT / PAT (memo rows).')
pl.header(k='FY22A memo')

pl.section('1. Interest Income & Expense')
pl.row('int_loans', 'Interest income on loans', h=[1784.17, 2856.40, 3791.39, 6062.38], e='=[SP!m_int]')
pl.row('int_oth', 'Other interest income (investments, bank deposits, security deposits)',
       h=[32.77, 47.65, 83.11, 78.43], e='=[SP!treas_inc]')
pl.row('int_tot', 'Total interest income', f='=[int_loans]+[int_oth]', k=1458.56, bold=True)
pl.row('int_g', 'Interest income growth (%, YoY)', f=G('int_tot'), fmt=PCT)
pl.row('fc', 'Finance costs', h=[595.28, 955.10, 1515.09, 2766.67], k=509.29, e='=[SP!m_fc]')
pl.row('fc_g', 'Finance costs growth (%, YoY)', f=G('fc'), fmt=PCT)
pl.row('nii', 'Net Interest Income (NII = total interest income - finance costs)', f='=[int_tot]-[fc]',
       kf='=[int_tot]-[fc]', bold=True, shade=True)
pl.row('nii_g', 'NII growth (%, YoY)', f=G('nii'), fmt=PCT)

pl.section('2. Non-Interest & Other Income')
pl.row('fee_ins', '  Insurance commission income', h=[3.41, 1.79, 38.70, 129.07], e='=[a_ins]*(1-[a_inscut])*[DA!avg_aum]')
pl.row('fee_core', '  Other fees (foreclosure, value-added services, charges, collection)',
       h=['=[fee_fc]+[fee_vas]+[fee_chg]'] * 4, e='=[a_fee]*[DA!avg_aum]')
pl.row('fee', 'Fees & commission income', f='=[fee_ins]+[fee_core]', k=48.55, bold=True)
pl.row('fee_g', 'Fee & commission income growth (%, YoY)', f=G('fee'), fmt=PCT)
pl.row('fee_fc', '    memo: foreclosure income', h=[26.19, 31.72, 35.59, 78.11])
pl.row('fee_vas', '    memo: fees on value-added services & products', h=[0, 14.10, 39.83, 116.75])
pl.row('fee_chg', '    memo: bounce / penal / collection and other charges', h=[31.94, 25.61, 78.14, 95.82])
pl.row('rent', 'Rental income (operating lease - run-off)', h=[27.72, 25.54, 16.86, 8.51], k=26.44, e='=[a_rent]')
pl.row('fv', 'Net gain / (loss) on fair value changes', h=[4.45, 2.15, -13.72, 4.28], k=2.67, e='=[a_fv]')
pl.row('derec', 'Net gain on derecognition (direct assignment; FY24A-25A include NPA-sale gains)',
       h=[29.68, 108.54, 106.14, 216.83], k=0, e='=[a_derec]')
pl.row('oi', 'Other income', h=[69.70, 38.32, 33.08, 5.47], k=30.86, e='=[a_oi]')
pl.row('nonint', 'Total non-interest & other income', f='=[fee]+[rent]+[fv]+[derec]+[oi]',
       kf='=[fee]+[rent]+[fv]+[derec]+[oi]', bold=True)
pl.row('nonint_g', 'Non-interest income growth (%, YoY)', f=G('nonint'), fmt=PCT)
pl.row('totinc', 'Memo: total income (interest + non-interest)', f='=[int_tot]+[nonint]', kf='=[int_tot]+[nonint]')

pl.r += 1
pl.row('nti', 'Net Total Income (NTI = NII + non-interest income)', f='=[nii]+[nonint]', kf='=[nii]+[nonint]',
       bold=True, shade=True)
pl.row('nti_g', 'NTI growth (%, YoY)', f=G('nti'), fmt=PCT)

pl.section('3. Operating Expenses')
pl.row('emp', 'Employee benefits expense (incl. share-based payments)', h=[514.80, 444.42, 636.22, 1017.54], k=409.86,
       e='=[opex]*[a_empsh]')
pl.row('dep', 'Depreciation & amortisation', h=[61.41, 59.31, 65.10, 94.14], k=49.49, e='=[opex]*[a_depsh]')
pl.row('oe', 'Other expenses', h=[226.84, 303.63, 575.53, 983.77], k=145.26, e='=[opex]-[emp]-[dep]')
pl.row('opex', 'Total operating expenditure', hf='=[emp]+[dep]+[oe]', kf='=[emp]+[dep]+[oe]',
       e='=[a_opex]*[DA!avg_aum]', bold=True)
pl.row('opex_g', 'Opex growth (%, YoY)', f=G('opex'), fmt=PCT)
pl.row('esop_chg', '  memo: share-based payment charge within employee cost', h=[150.63, 99.63, 108.90, 69.90])
pl.row('cti', 'Cost to Net Total Income (%)', f='=[opex]/[nti]', kf='=[opex]/[nti]', fmt=PCT)
pl.row('opaum', 'Opex / average AUM (%)', f='=[opex]/[DA!avg_aum]', fmt=PCT)
pl.row('opa', 'Opex / average total assets (%)', f='=[opex]/AVERAGE([BS!ta@p],[BS!ta])', fmt=PCT)

pl.r += 1
pl.row('ppop', 'Pre-Provisioning Operating Profit (PPOP)', f='=[nti]-[opex]', kf='=[nti]-[opex]', bold=True, shade=True)
pl.row('ppop_g', 'PPOP growth (%, YoY)', f=G('ppop'), fmt=PCT)

pl.section('4. Credit Cost')
pl.row('imp', 'Impairment on financial instruments (FY27E+: total credit cost incl. NPA-sale losses)',
       h=[-144.53, 72.02, 1458.17, 1104.13], k=68.61, e='=[a_cc]*[DA!avg_aum]')
pl.row('derec_l', 'Net loss on derecognition (sale of non-performing assets)', h=[10.87, 0, 94.41, 105.79], k=0,
       e=[0, 0, 0, 0])
pl.row('cred', 'Total credit cost (company basis)', f='=[imp]+[derec_l]', kf='=[imp]+[derec_l]', bold=True)
pl.row('cred_g', 'Credit cost growth (%, YoY)', f=G('cred'), fmt=PCT)
pl.row('cc', 'Credit cost / average AUM (%) - company basis', f='=[cred]/[DA!avg_aum]', fmt=PCT)
pl.row('ccl', 'Credit cost / average gross on-book loans (%)', f='=[cred]/AVERAGE([AQ!gross@p],[AQ!gross])', fmt=PCT)

pl.r += 1
pl.row('pbtx', 'Profit before exceptional items and tax', f='=[ppop]-[cred]', kf='=[ppop]-[cred]', bold=True)
pl.row('exc', 'Exceptional items: gain / (charge)', h=[21.21, 1221.20, 0, 0], k=0, e=[0, 0, 0, 0])
pl.row('pbt', 'Profit Before Tax', f='=[pbtx]+[exc]', kf='=[pbtx]+[exc]', bold=True, shade=True)
pl.row('pbt_rep', 'Memo: PBT as reported (audited)', h=[766.57, 2538.54, -135.40, 723.61], k=384.57)
pl.row('pbt_g', 'PBT growth (%, YoY)', f=G('pbt'), fmt=PCT)

pl.section('Tax')
pl.row('tax_c', 'Current tax', h=[24.18, 610.13, 0, 57.34], k=0, e='=[a_etr]*[pbt]')
pl.row('tax_p', 'Tax pertaining to earlier years', h=[0, -9.73, 0.26, -0.01], k=-2.27, e=[0, 0, 0, 0])
pl.row('tax_d', 'Deferred tax charge / (credit)', h=[157.45, -117.82, -37.32, 124.47], k=93.64, e=[0, 0, 0, 0])
pl.row('tax', 'Total tax expense', f='=[tax_c]+[tax_p]+[tax_d]', kf='=[tax_c]+[tax_p]+[tax_d]', bold=True)
pl.row('etr', 'Effective tax rate (%)', f='=[tax]/[pbt]', fmt=PCT)

pl.r += 1
pl.row('pat', 'Profit After Tax (PAT)', f='=[pbt]-[tax]', kf='=[pbt]-[tax]', bold=True, shade=True)
pl.row('pat_rep', 'Memo: PAT as reported (audited)', h=[584.94, 2055.96, -98.34, 541.81], k=293.20)
pl.row('pat_g', 'PAT growth (%, YoY; "n/m" off a loss)', f='=IF([pat@p]>0,[pat]/[pat@p]-1,"n/m")', fmt=PCT)
pl.row('oci', 'Other comprehensive income (net of tax)', h=[1.36, 0.83, -14.08, 24.70], k=1.64, e=[0, 0, 0, 0])
pl.row('tci', 'Total comprehensive income', f='=[pat]+[oci]', bold=True)

pl.section('Dividend')
pl.row('dps', 'Dividend per share declared for the year (Rs, FV Rs 2)', h=[2.00, 2.00, 0, 0], k=0.40,
       e='=ROUND([a_payout]*[pat]/[BS!shares],1)')
pl.row('div', 'Dividend declared for the year (Rs Cr)', f='=[dps]*[BS!shares]')
pl.row('div_paid', 'Dividend paid in the year (Rs Cr; forecast: prior-year dividend paid after AGM)',
       h=[30.60, 307.41, 0, 0], e='=[div@p]')
pl.row('payout', 'Payout ratio (%, declared / PAT)', f='=IF([pat]>0,[div]/[pat],0)', fmt=PCT)

pl.section('Per-Share Data')
pl.row('wsh', 'Shares used for forecast EPS (Cr): FY27E closing (QIP on 13-Apr-26), then average',
       e=['=[BS!shares]'] + ['=AVERAGE([BS!shares@p],[BS!shares])'] * 3)
pl.row('eps', 'EPS (Rs) - reported basic (A) / PAT / weighted shares (E)', hf='=[eps_rep]', kf='=[eps_rep]',
       e='=[pat]/[wsh]', bold=True, shade=True)
pl.row('eps_rep', 'EPS as reported - basic (Rs)', h=[7.64, 26.75, -1.27, 6.84], k=4.09)

pl.section('Assumptions - P&L Drivers (FY27E-30E)', years=True)
pl.row('a_ins', 'Insurance commission, % of average AUM (before regulatory change)', hf='=[fee_ins]/[DA!avg_aum]',
       e=pc([0.28, 0.28, 0.28, 0.28]), fmt=PCT)
pl.row('a_inscut', 'Haircut on insurance commission (%) - proposed regulation, from FY28E', e=pc([0, 40, 40, 40]), fmt=PCT)
pl.row('a_fee', 'Other fees, % of average AUM', hf='=[fee_core]/[DA!avg_aum]', e=pc([0.82, 0.81, 0.79, 0.78]), fmt=PCT)
pl.row('a_rent', 'Rental income (Rs Cr, absolute)', e=[4.5, 3.0, 2.0, 1.0])
pl.row('a_fv', 'Net fair value gain (Rs Cr, absolute)', e=[2.0, 2.0, 2.0, 2.0])
pl.row('a_derec', 'Direct-assignment gain (Rs Cr, absolute)', e=[110.0, 160.0, 200.0, 240.0])
pl.row('a_oi', 'Other income (Rs Cr, absolute)', e=[10.0, 10.0, 12.0, 14.0])
pl.row('a_opex', 'Opex, % of average AUM', hf='=[opaum]', e=pc([3.95, 3.58, 3.28, 3.12]), fmt=PCT)
pl.row('a_empsh', 'Employee cost, % of opex', hf='=[emp]/[opex]', e=pc([44.5, 45.0, 45.0, 45.0]), fmt=PCT)
pl.row('a_depsh', 'Depreciation, % of opex', hf='=[dep]/[opex]', e=pc([4.7, 4.6, 4.5, 4.5]), fmt=PCT)
pl.row('a_cc', 'Total credit cost, % of average AUM', hf='=[cc]', e=pc([2.10, 1.85, 1.72, 1.72]), fmt=PCT)
pl.row('a_etr', 'Effective tax rate (%)', hf='=[etr]', e=pc([25.2, 25.2, 25.2, 25.2]), fmt=PCT)
pl.row('a_payout', 'Dividend payout (%, of PAT)', hf='=[payout]', e=pc([0, 0, 8, 10]), fmt=PCT)
pl.note('Basis for FY27E-30E (earnings calls of 17-Jul-2026 and 09-Oct-2026 plus H1FY27 actuals: PAT Rs 683 Cr, '
        '5.0x H1FY26). Opex/AUM 4.06% / 4.15% in Q1 / Q2 (company basis, about 10 bps above the model simple-average basis) '
        'guided to fall structurally with 10-25 bp quarterly swings; credit cost 2.40% / 2.19% guided to keep improving; '
        'exit RoA of 3.0-3.5% targeted by June 2028. The proposed insurance-commission regulation (management: absorbable) '
        'is modelled as a 40% haircut from FY28E. Dividend: nil declared FY25A-26A to conserve capital; token payout from '
        'FY29E is a house assumption.')

###############################################################################
# BS
###############################################################################
bs = Sheet('BS', 'BALANCE SHEET - STANDALONE (Rs Cr)')
bs.note('Audited standalone Ind-AS. FY25A (restated) and FY26A from AR2026; FY24A from AR2025 / AR2024; FY23A (restated) '
        'from AR2024; FY22A opening (col K) from AR2023. Every historical column ties to reported Total Assets. FY27E-30E: '
        '"Cash & bank balances" is the balancing item, CHECK row = 0.00.')
bs.header(k='FY22A memo')
bs.section('Liabilities & Equity')
bs.row('esc', 'Equity share capital (FV Rs 2, net of ESOP-trust shares)', h=[153.59, 154.11, 154.58, 161.59], k=152.98,
       e='=[shares]*[fv_ps]')
bs.row('oth_eq', 'Other equity', h=[6271.11, 7962.29, 7969.40, 10135.97], k=5561.52,
       e='=[oth_eq@p]+[PL!pat]+[PL!oci]+[a_esop]+[a_raise]-[a_rexp]-([a_raise]/[a_price])*[fv_ps]-[PL!div_paid]')
bs.row('nw', 'Net worth', f='=[esc]+[oth_eq]', kf='=[esc]+[oth_eq]', bold=True, shade=True)
bs.row('ds', 'Debt securities (NCDs)', h=[950.24, 1227.09, 1663.99, 14790.18], k=660.30, e='=[a_ncd]*[borr_tot]')
bs.row('bor', 'Borrowings other than debt securities (term loans, CC/WCDL, CP, ECB)',
       h=[9804.07, 13616.13, 23978.97, 32933.13], k=5576.69, e='=[borr_tot]-[ds]-[sub]')
bs.row('sub', 'Subordinated liabilities (incl. perpetual debt)', h=[365.27, 236.91, 237.59, 374.99], k=488.82,
       e='=[a_sub]*[borr_tot]')
bs.row('borr_tot', 'Total borrowings', hf='=[ds]+[bor]+[sub]', kf='=[ds]+[bor]+[sub]', e='=[a_lev]*[loans]', bold=True)
bs.row('lease', 'Lease liabilities', h=[89.58, 135.59, 200.69, 337.50], k=47.61, e='=[lease@p]*(1+[a_leaseg])')
bs.row('oth_l', 'Other liabilities & provisions (payables, derivatives, other)', h=[387.96, 704.10, 688.76, 1487.52],
       k=321.74, e='=[a_othl]*[loans]')
bs.row('tl', 'Total Liabilities & Equity', f='=[nw]+[borr_tot]+[lease]+[oth_l]', kf='=[nw]+[borr_tot]+[lease]+[oth_l]',
       bold=True, shade=True)

bs.section('Assets')
bs.row('loans', 'Loans (net of ECL allowance)', h=[15229.45, 22046.41, 32694.96, 55951.49], k=10678.37, e='=[DA!net]')
bs.row('inv', 'Investments (government securities, T-bills, repo, security receipts)',
       h=[510.14, 878.33, 1256.35, 2490.46], k=819.71, e='=[a_inv]*[borr_tot]')
bs.row('fa', 'Fixed assets (PPE, right-of-use, intangibles, investment property)', h=[211.77, 194.46, 254.23, 427.30],
       k=174.86, e='=[fa@p]*(1+[a_fag])')
bs.row('taxa', 'Tax assets (current and deferred)', h=[160.27, 335.12, 346.99, 206.08], k=309.20, e='=[taxa@p]')
bs.row('oth_a', 'Other assets (derivatives, receivables, other financial & non-financial)',
       h=[433.03, 313.34, 309.14, 851.85], k=181.16, e='=[a_otha]*[loans]')
bs.row('ahfs', 'Assets held for sale (FY23A: housing subsidiary)', h=[819.73, 0.02, 0.02, 0.02], k=109.20,
       e='=[ahfs@p]')
bs.row('cash', 'Cash, cash equivalents & other bank balances (balancing item)', h=[657.43, 268.54, 32.29, 293.68],
       k=537.16, e='=[tl]-[loans]-[inv]-[fa]-[taxa]-[oth_a]-[ahfs]')
bs.row('ta', 'Total Assets', f='=[loans]+[inv]+[fa]+[taxa]+[oth_a]+[ahfs]+[cash]',
       kf='=[loans]+[inv]+[fa]+[taxa]+[oth_a]+[ahfs]+[cash]', bold=True, shade=True)
bs.r += 1
bs.row('ta_rep', 'Memo: reported Total Assets (audited)', h=[18021.82, 24036.22, 34893.98, 60220.88], k=12809.66)
bs.row('chk', 'CHECK: Total Assets - Total Liabilities & Equity (must = 0)', f='=ROUND([ta]-[tl],4)',
       kf='=ROUND([ta]-[tl],4)')
bs.row('chk_rep', 'CHECK: model Total Assets - reported (historical, rounding only)', hf='=ROUND([ta]-[ta_rep],2)',
       kf='=ROUND([ta]-[ta_rep],2)')
bs.row('cash_ta', 'Memo: cash & bank / total assets (%) - liquidity sanity check', f='=[cash]/[ta]', kf='=[cash]/[ta]',
       fmt=PCT)

bs.section('Per-share inputs')
bs.row('shares', 'Period-end shares on balance sheet (Cr, FV Rs 2)', hf='=[esc]/[fv_ps]', kf='=[esc]/[fv_ps]',
       e='=[shares@p]+[a_shr]+[a_raise]/[a_price]')
bs.row('bvps', 'Book value per share (Rs)', f='=[nw]/[shares]', kf='=[nw]/[shares]')

bs.section('Assumptions - Balance Sheet Drivers (FY27E-30E)', years=True)
bs.row('a_lev', 'Total borrowings / net loans (x)', hf='=[borr_tot]/[loans]', e=[0.869, 0.869, 0.855, 0.868], fmt='0.000"x"')
bs.row('a_ncd', 'Debt securities, % of total borrowings', hf='=[ds]/[borr_tot]', e=pc([30.0, 30.0, 30.0, 30.0]), fmt=PCT)
bs.row('a_sub', 'Subordinated liabilities, % of total borrowings', hf='=[sub]/[borr_tot]', e=pc([1.8, 2.2, 2.2, 2.2]), fmt=PCT)
bs.row('a_leaseg', 'Lease liabilities growth (%) - branch build-out', hf='=[lease]/[lease@p]-1', e=pc([35, 25, 18, 15]), fmt=PCT)
bs.row('a_othl', 'Other liabilities & provisions, % of net loans', hf='=[oth_l]/[loans]', e=pc([2.00, 1.95, 1.90, 1.90]), fmt=PCT)
bs.row('a_inv', 'Investments, % of total borrowings', hf='=[inv]/[borr_tot]', e=pc([5.0, 5.0, 5.0, 5.0]), fmt=PCT)
bs.row('a_fag', 'Fixed assets growth (%)', hf='=[fa]/[fa@p]-1', e=pc([32, 24, 18, 15]), fmt=PCT)
bs.row('a_otha', 'Other assets, % of net loans', hf='=[oth_a]/[loans]', e=pc([1.50, 1.50, 1.50, 1.50]), fmt=PCT)
bs.row('a_raise', 'Equity capital raised (Rs Cr, gross)', h=[0, 0, 0, 1500], e=[2500, 3000, 3000, 0])
bs.row('a_price', 'Issue price (Rs per share) - FY27E actual QIP; FY28E-30E house assumption', h=[None] * 4,
       e=[370.75, 500, 575, 650])
bs.row('a_rexp', 'Issue expenses (Rs Cr)', e=[28.0, 30.0, 40.0, 0])
bs.row('a_shr', 'Shares issued on ESOP exercise (Cr shares)', e=[0.10, 0.10, 0.10, 0.10], fmt='0.000')
bs.row('a_esop', 'ESOP charge + option-exercise premium credited to equity (Rs Cr)', e=[250.0, 150.0, 165.0, 180.0])
bs.row('fv_ps', 'Face value per share (Rs)', h=[2, 2, 2, 2], k=2, e=[2, 2, 2, 2], fmt=NUM0)
bs.note('Capital: Rs 1,500 Cr preferential issue to the promoter in FY26A; Rs 2,500 Cr QIP on 13-Apr-2026 (6.74 Cr shares '
        'at Rs 370.75), which management called sufficient for four to five quarters against a Rs 5,500 Cr approval. The '
        'model adds a Rs 3,000 Cr raise in FY28E (unused approval) and a further Rs 3,000 Cr in FY29E (house assumption, '
        'needed to hold CRAR above ~17% at the modelled growth). Borrowings / net loans (0.86x Mar-26, 0.85x Sep-26) is tuned '
        'so the balancing cash line stays small and positive, consistent with the near-nil on-balance-sheet cash the company '
        'runs (liquidity of Rs 6,526 Cr at Sep-26 is mostly undrawn bank lines).')

###############################################################################
# Disbursement-AUM
###############################################################################
GRP = [('msme', 'MSME & commercial (business, mid-market/NBFC, machinery, professional, CV, shopkeeper)',
        [5257, 9260, 12942, 19058], [32, 32, 28, 24]),
       ('pc', 'Consumer & personal (instant, prime PL, consumer durable)', [2578, 5855, 8098, 16381], [63, 36, 30, 26]),
       ('lap', 'Loan against property', [1811, 4072, 8466, 16935], [38, 34, 30, 27]),
       ('poc', 'Pre-owned car', [2266, 3647, 4883, 5392], [-9, 8, 10, 10]),
       ('gold', 'Gold loan (separately disclosed from FY26A)', [0, 0, 0, 1299], [166, 100, 60, 40]),
       ('edu', 'Education loan (separately disclosed from FY26A)', [0, 0, 0, 876], [231, 75, 50, 35]),
       ('goth', 'Others incl. discontinued book (balancing to total AUM)', [4231, 2169, 1242, 407], [-20, -20, -20, -20])]

da = Sheet('DA', 'AUM BUILD, DISBURSEMENTS & FRANCHISE METRICS (Rs Cr)')
da.note('AUM = on-book gross loans plus assigned / co-lent pool managed by the company (and credit substitutes). Product-group '
        'AUM FY23A-26A from the annual reports and the Q4FY26 presentation; group definitions were redrawn over the years, '
        'so FY23A-24A "Others" includes the discontinued book. FY27E-30E: AUM growth by product group is the primary driver; '
        'total AUM is the sum of the groups and on-book loans follow from the off-book share and ECL cover.')
da.header(k='FY22A memo')
da.section('1. AUM by Product Group')
for key, lab, vals, gr in GRP:
    da.row(key, lab, h=vals, e=f'=[{key}@p]*(1+[g_{key}])')
da.row('aum', 'Total AUM (Rs Cr)', f='=' + '+'.join(f'[{g[0]}]' for g in GRP), k=11765, bold=True, shade=True)
da.row('aum_rep', 'Memo: AUM as reported', h=[16143, 25003, 35631, 60348], k=11765)
da.row('aum_chk', 'CHECK: sum of groups - reported AUM (rounding)', hf='=ROUND([aum]-[aum_rep],0)')
da.row('aum_g', 'AUM growth (%, YoY)', f='=[aum]/[aum@p]-1', fmt=PCT, bold=True)
da.row('avg_aum', 'Average AUM (simple average of opening and closing)', f='=AVERAGE([aum@p],[aum])')
da.row('off_pct', 'Off-book / non-loan share of AUM (%)', hf='=[off]/[aum]', e=pc([5.0, 5.0, 5.0, 5.0]), fmt=PCT)
da.row('off', 'AUM not in gross loans', hf='=[aum]-[gross]', e='=[aum]*[off_pct]')
da.row('gross', 'On-book gross loans', hf='=[AQ!gross]', kf='=[AQ!gross]', e='=[aum]-[off]', bold=True)
da.row('ecl_pct', 'ECL allowance on loans, % of gross', f='=[AQ!ecl_cov]', kf='=[AQ!ecl_cov]', fmt=PCT)
da.row('net', 'On-book net loans (feeds BS)', hf='=[BS!loans]', kf='=[BS!loans]', e='=[gross]*(1-[ecl_pct])', bold=True,
       shade=True)
da.row('net_g', 'Net loan growth (%, YoY)', f='=[net]/[net@p]-1', fmt=PCT)

da.section('2. AUM Growth and Mix by Product Group', years=True, k='FY22A memo')
for key, lab, vals, gr in GRP:
    da.row(f'g_{key}', f'Growth: {lab.split(" (")[0]}',
           hf=f'=IFERROR([{key}]/[{key}@p]-1,"n/m")', e=pc(gr), fmt=PCT)
    da.pending = [x for x in da.pending if not (x[0] == da.rows[f'g_{key}'] and x[1] == 'B')]
for key, lab, vals, gr in GRP:
    da.row(f'm_{key}', f'Mix: {lab.split(" (")[0]}', f=f'=[{key}]/[aum]', fmt=PCT)

da.section('3. Disbursements', years=True, k='FY22A memo')
da.row('disb', 'Disbursements (Rs Cr) - disclosed FY22A-24A; FY27E-30E house estimate', h=[15751, 33289, None, None],
       k=7524, e='=[disb_r]*[avg_aum]', bold=True)
da.row('disb_r', 'Disbursements / average AUM (x)', h=['=[disb]/AVERAGE([aum@p],[aum])'] * 2 + [None, None],
       e=[0.86, 0.85, 0.83, 0.82], fmt=XR)
da.row('disb_g', 'Disbursement growth (%, YoY)', h=['=[disb]/[disb@p]-1'] * 2 + [None, None],
       e=['n.d.', '=[disb]/[disb@p]-1', '=[disb]/[disb@p]-1', '=[disb]/[disb@p]-1'], fmt=PCT)

da.section('4. Franchise & Productivity', years=True, k='FY22A memo')
da.row('br', 'Branches (nos., year-end; FY25A not disclosed on a comparable basis)', h=[85, 102, None, 500],
       e=[920, 1230, 1500, 1720], fmt=NUM0)
da.row('br_gold', '  of which gold-loan branches', h=[0, 0, 0, 400], e=[800, 1100, 1350, 1550], fmt=NUM0)
da.row('emp', 'Employees (nos.)', h=[2452, 2384, 3594, 5860], e=[8200, 10000, 11700, 13300], fmt=NUM0)
da.row('aum_br', 'AUM per branch (Rs Cr)', h=['=[aum]/[br]', '=[aum]/[br]', None, '=[aum]/[br]'], e='=[aum]/[br]')
da.row('aum_emp', 'AUM per employee (Rs Cr)', f='=[aum]/[emp]')
da.row('pat_emp', 'PAT per employee (Rs Cr)', f='=[PL!pat]/[emp]', fmt='0.000')
da.note('Guidance (calls of 17-Jul and 09-Oct-2026): 35-40% AUM CAGR "over the next couple of years" and an aspiration of '
        '5-6x AUM over five years from Mar-25. H1FY27 AUM rose 22.6% to Rs 74,008 Cr (+55% YoY), so FY27E is set at ~44% '
        'and FY28E ~36%, easing to ~27% by FY30E (about 5.5x Mar-25). About 400 gold-loan branches to be added in FY27 '
        '(400 at Mar-26, 550 at Sep-26). FY27E disbursements cross-check: implied Q1 / Q2 disbursements of ~Rs 14,000 Cr / '
        'Rs 15,900 Cr (see Quarterly tab).')

###############################################################################
# Segment Profile
###############################################################################
sp = Sheet('SP', 'PRODUCT, YIELD & FUNDING PROFILE (ONE Ind AS 108 segment - financing)')
sp.note('Poonawalla Fincorp reports a single operating segment. In place of a segment P&L this tab carries the product '
        'mix, a product-weighted yield build (drives PL interest on loans) and a three-instrument cost-of-funds build '
        '(drives PL finance costs).')
sp.header(k='FY22A memo')
sp.section('1. Product Mix (% of AUM, year-end)')
for key, lab, vals, gr in GRP:
    sp.row(f'mx_{key}', lab.split(' (')[0], f=f'=[DA!m_{key}]', fmt=PCT)

sp.section('2. Yield Build - LIVE DRIVER for PL interest on loans (FY27E-30E)', years=True, k='FY22A memo')
YLD = {'msme': ([14.0, 14.5, 14.2, 14.4], [14.4, 14.5, 14.5, 14.4]),
       'pc': ([20.0, 21.5, 20.5, 21.8], [21.8, 21.8, 21.7, 21.5]),
       'lap': ([10.8, 11.2, 11.2, 11.0], [11.1, 11.2, 11.2, 11.1]),
       'poc': ([15.0, 15.2, 15.2, 15.0], [15.0, 15.1, 15.1, 15.0]),
       'gold': ([None, None, None, 16.0], [17.0, 17.0, 16.8, 16.6]),
       'edu': ([None, None, None, 11.5], [11.8, 11.9, 11.9, 11.8]),
       'goth': ([13.0, 13.0, 12.0, 12.0], [12.0, 12.0, 12.0, 12.0])}
for key, lab, vals, gr in GRP:
    h_, e_ = YLD[key]
    sp.row(f'y_{key}', f'Indicative yield: {lab.split(" (")[0]}', h=[None if v is None else v / 100 for v in h_],
           e=pc(e_), fmt=PCT)
num_avg = '+'.join(f'N([y_{g[0]}])*AVERAGE([DA!{g[0]}@p],[DA!{g[0]}])' for g in GRP)
num_cls = '+'.join(f'N([y_{g[0]}])*[DA!{g[0]}]' for g in GRP)
sp.row('mix_y', 'AUM-mix weighted indicative yield (%)  [FY23A on closing mix]',
       h=[f'=({num_cls})/[DA!aum]'] + [f'=({num_avg})/[DA!avg_aum]'] * 3, e=f'=({num_avg})/[DA!avg_aum]', fmt=PCT)
sp.row('calib', 'Realisation factor: book yield / indicative yield (x)', hf='=[yld]/[mix_y]',
       e=[0.926, 0.930, 0.929, 0.928], fmt='0.000"x"')
sp.row('avg_loans', 'Average net loans', f='=AVERAGE([BS!loans@p],[BS!loans])')
sp.row('yld', 'Yield on average net loans (%) - implied (A) / mix x factor (E)', hf='=[PL!int_loans]/[avg_loans]',
       e='=[mix_y]*[calib]', fmt=PCT, bold=True, shade=True)
sp.row('m_int', 'Model interest on loans (Rs Cr)', f='=[yld]*[avg_loans]', bold=True)
sp.row('m_ratio', 'Memo: Model / audited interest on loans', hf='=[m_int]/[PL!int_loans]', fmt=PCT)
sp.row('treas_base', 'Treasury base: opening cash, bank balances & investments', f='=[BS!cash@p]+[BS!inv@p]')
sp.row('treas_y', 'Yield on treasury base (%)', hf='=[PL!int_oth]/[treas_base]', e=pc([5.0, 5.0, 5.0, 5.0]), fmt=PCT)
sp.row('treas_inc', 'Treasury & other interest income (Rs Cr)', hf='=[PL!int_oth]', e='=[treas_y]*[treas_base]')
sp.row('chk_int', 'Check: model interest income - PL total (must = 0)', f='=ROUND([m_int]+[treas_inc]-[PL!int_tot],1)')
sp.note('Indicative yields by group are house estimates anchored on the disclosed product ROI ranges (instant loans 22-29%, '
        'prime PL 13-16%, LAP 9.75-12%, pre-owned car 14-16%, business loans 17-22%, mid-market 10-12%, gold 11-28%, '
        'education 10.5-13%); they are not company disclosures. The realisation factor reconciles them to the book yield '
        '(13.77% / 15.33% / 13.85% / 13.68% FY23A-26A; H1FY27 annualised ~14.3%, Q2FY27 ~14.6%). Company portfolio yield '
        '14.08% in Q2FY27 with disbursement yield ~200 bps higher supports a FY27E of ~14.5% on average net loans. Treasury '
        'income is struck on the OPENING balance so the cash plug creates no circular reference.')

sp.section('3. Cost of Funds Build - LIVE DRIVER for PL finance costs (FY27E-30E)', years=True, k='FY22A memo')
sp.row('b_ncd', 'Debt securities (NCDs) - period end', f='=[BS!ds]', kf='=[BS!ds]')
sp.row('b_oth', 'Borrowings other than debt securities (banks, FIs, CP, ECB) - period end', f='=[BS!bor]', kf='=[BS!bor]')
sp.row('b_sub', 'Subordinated liabilities - period end', f='=[BS!sub]', kf='=[BS!sub]')
sp.row('b_tot', 'Total borrowings', f='=[b_ncd]+[b_oth]+[b_sub]', kf='=[b_ncd]+[b_oth]+[b_sub]', bold=True)
sp.row('r_ncd', 'Cost of debt securities (%, on average)', hf='=[i_ncd]/AVERAGE([b_ncd@p],[b_ncd])',
       e=pc([7.80, 7.98, 7.98, 7.94]), fmt=PCT)
sp.row('r_oth', 'Cost of other borrowings (%, on average)', hf='=[i_oth]/AVERAGE([b_oth@p],[b_oth])',
       e=pc([7.22, 7.43, 7.43, 7.40]), fmt=PCT)
sp.row('r_sub', 'Cost of subordinated debt (%, on average)', hf='=[i_sub]/AVERAGE([b_sub@p],[b_sub])',
       e=pc([9.00, 8.80, 8.70, 8.60]), fmt=PCT)
sp.row('r_misc', 'Lease interest & other borrowing costs, % of average borrowings', hf='=[i_misc]/AVERAGE([b_tot@p],[b_tot])',
       e=pc([0.12, 0.12, 0.12, 0.12]), fmt=PCT)
sp.row('i_ncd', 'Interest on debt securities (Rs Cr)', h=[64.21, 80.72, 109.91, 748.78],
       e='=[r_ncd]*AVERAGE([b_ncd@p],[b_ncd])')
sp.row('i_oth', 'Interest on other borrowings (Rs Cr)', h=[461.84, 827.36, 1354.92, 1933.03],
       e='=[r_oth]*AVERAGE([b_oth@p],[b_oth])')
sp.row('i_sub', 'Interest on subordinated liabilities (Rs Cr)', h=[49.68, 18.47, 15.44, 31.53],
       e='=[r_sub]*AVERAGE([b_sub@p],[b_sub])')
sp.row('i_misc', 'Lease interest, other borrowing costs, security-deposit interest (Rs Cr)', h=[19.55, 28.55, 34.82, 53.33],
       e='=[r_misc]*AVERAGE([b_tot@p],[b_tot])')
sp.row('m_fc', 'Model finance costs (Rs Cr)', f='=[i_ncd]+[i_oth]+[i_sub]+[i_misc]', bold=True)
sp.row('fc_ratio', 'Memo: Model / audited finance costs', hf='=[m_fc]/[PL!fc]', fmt=PCT)
sp.row('cof', 'Blended cost of borrowings (%, finance costs / average borrowings)', f='=[m_fc]/AVERAGE([b_tot@p],[b_tot])',
       fmt=PCT, bold=True)
sp.row('spread_m', 'Model spread: loan yield - cost of borrowings (%)', f='=[yld]-[cof]', fmt=PCT, bold=True, shade=True)
sp.row('nimf', 'NIM incl. fees: (NII + non-interest income) / average net loans (%)', f='=[PL!nti]/[avg_loans]', fmt=PCT)
sp.note('Company cost of borrowing: 8.07% Q4FY25, 8.04% / 7.69% / 7.65% / 7.63% in Q1-Q4FY26, 7.72% / 7.76% in Q1-Q2FY27. '
        'The model ratio (all finance costs on a two-point average) differs from the company daily-average figure, most in '
        'high-growth years. The historical instrument rates are distorted by intra-year issuance (NCDs rose from Rs 1,664 Cr '
        'to Rs 14,790 Cr in FY26A). FY27E ~7.5% on this model basis (H1 finance cost Rs 1,957 Cr; a two-point average on back-ended borrowing reads '
        'below the company 7.7-7.8%); FY28E carries ~20 bps of rate-hike transmission (management has passed on 25 bps to '
        'borrowers and expects limited impact).')

sp.section('4. Borrowing Mix (% of total borrowings)')
sp.header(['Sep-25', 'Mar-26', 'Sep-26'], ['B', 'C', 'D'])
for key, lab, vals in [('bm_tl', 'Term loans', [44, 48, 53]), ('bm_cc', 'Cash credit / WCDL', [10, 7, 7]),
                       ('bm_cp', 'Commercial paper', [10, 6, 4]), ('bm_ncd', 'NCDs', [26, 31, 30]),
                       ('bm_ecb', 'External commercial borrowings', [8, 6, 5]), ('bm_sd', 'Subordinated debt', [1, 1, 1]),
                       ('bm_o', 'Others', [1, 1, 0]), ('bl_bank', 'By lender: banks', [61, 59, 62]),
                       ('bl_fi', 'By lender: financial institutions', [10, 8, 8]),
                       ('bl_mf', 'By lender: mutual funds', [17, 18, 14]),
                       ('bl_ins', 'By lender: insurers', [4, 5, 5]), ('bl_o', 'By lender: others', [8, 10, 11])]:
    r = sp.row(key, lab)
    for c, v in zip(['B', 'C', 'D'], pc(vals)):
        sp.pending.append((r, c, v, PCT, False))
sp.note('Long-term rating AAA (Stable) and short-term A1+ from CRISIL and CARE. Percentages are as shown in the investor '
        'presentation and may not add to 100 because of rounding.')

sp.section('5. Product Card (Q2FY27 presentation)')
sp.header(['AUM Rs Cr', '% of AUM', 'Typical ROI', 'Max tenure'], ['B', 'C', 'D', 'E'], first='Product')
for i, (lab, a, roi, ten) in enumerate([
        ('Loan against property (Rs 51 lakh - 25 Cr)', 20013, '9.75-12%', '15 years'),
        ('Instant consumer loan (Rs 50k - 5 lakh)', 15168, '22-29%', '36 months'),
        ('Mid-market & NBFC lending (Rs 20-50 Cr)', 11142, '10-12%', '36 months'),
        ('Business loan (Rs 5 lakh - 1 Cr)', 7303, '17-22%', '60 months'),
        ('Prime personal loan (Rs 1-75 lakh)', 6662, '13-16%', '84 months'),
        ('Pre-owned car (Rs 2 lakh - 1 Cr)', 5096, '14-16%', '72 months'),
        ('Gold loan (Rs 10k - 1 Cr)', 2355, '11-28%', '36 months'),
        ('Education loan (Rs 1 lakh - 3 Cr)', 1915, '10.5-13%', '15 years'),
        ('Commercial vehicle (Rs 75k - 2.5 Cr)', 1459, '10-20%', '72 months'),
        ('Machinery & medical equipment', 883, '9.5-14%', '84 months'),
        ('Consumer durable (Rs 5k - 5 lakh)', 859, 'up to 35%', '36 months'),
        ('Professional loan (doctors, CAs)', 790, '12-14%', '60 months'),
        ('Shopkeeper loan', 1, '18-22%', '48 months')]):
    r = sp.row(f'pc{i}', lab)
    sp.pending.append((r, 'B', a, NUM0, False))
    sp.pending.append((r, 'C', f'={a}/74008', PCT, False))
    sp.pending.append((r, 'D', roi, NUM, False))
    sp.pending.append((r, 'E', ten, NUM, False))

###############################################################################
# Asset Quality
###############################################################################
aq = Sheet('AQ', 'ASSET QUALITY & PROVISIONING (Rs Cr)')
aq.note('Stage-wise gross carrying amount and ECL from the AR credit-risk notes (loans at amortised cost). 90+ dpd Stage 3 '
        '= GNPA. FY27E-30E: GNPA %, Stage-3 coverage and total ECL cover are inputs.')
aq.header(k='FY22A memo')
aq.section('1. GNPA / NNPA / Coverage')
aq.row('gross', 'Gross on-book loans', hf='=[s1g]+[s2g]+[s3g]', kf='=[s1g]+[s2g]+[s3g]', e='=[DA!gross]')
aq.row('gnpa_p', 'Gross Stage 3 / GNPA (%, of gross loans)', hf='=[gnpa]/[gross]', kf='=[gnpa]/[gross]',
       e=pc([1.20, 1.18, 1.18, 1.18]), fmt=PCT, bold=True, shade=True)
aq.row('gnpa', 'Gross Stage 3 / GNPA (Rs Cr)', hf='=[s3g]', kf='=[s3g]', e='=[gnpa_p]*[gross]')
aq.row('pcr', 'Stage-3 provision coverage (Stage-3 ECL / Gross Stage 3)', hf='=[ecl3]/[gnpa]', kf='=[ecl3]/[gnpa]',
       e=pc([49.5, 50.0, 50.0, 50.0]), fmt=PCT)
aq.row('ecl3', 'Stage-3 ECL (Rs Cr)', hf='=[s3p]', kf='=[s3p]', e='=[pcr]*[gnpa]')
aq.row('nnpa', 'Net Stage 3 / NNPA (Rs Cr)', f='=[gnpa]-[ecl3]', kf='=[gnpa]-[ecl3]')
aq.row('nnpa_p', 'NNPA (%, of net loans)', f='=[nnpa]/[BS!loans]', kf='=[nnpa]/[BS!loans]', fmt=PCT, bold=True)
aq.row('ecl_cov', 'Total ECL on loans / gross loans (%)', hf='=([s1p]+[s2p]+[s3p])/[gross]',
       kf='=([s1p]+[s2p]+[s3p])/[gross]', e=pc([1.32, 1.28, 1.26, 1.26]), fmt=PCT)
aq.row('ecl_tot', 'Total ECL allowance on loans (Rs Cr)', f='=[ecl_cov]*[gross]', kf='=[ecl_cov]*[gross]')
aq.row('nnpa_nw', 'Net Stage 3 / Net worth (%)', f='=[nnpa]/[BS!nw]', kf='=[nnpa]/[BS!nw]', fmt=PCT)
aq.row('gnpa_rep', 'Memo: GNPA % as reported', h=pc([1.44, 1.16, 1.84, 1.44]), fmt=PCT)
aq.row('nnpa_rep', 'Memo: NNPA % as reported', h=pc([0.78, 0.59, 0.85, 0.74]), fmt=PCT)

aq.section('2. Credit Cost & Write-offs', years=True, k='FY22A memo')
aq.row('cc_amt', 'Total credit cost (P&L, incl. NPA-sale losses)', f='=[PL!cred]', kf='=[PL!cred]')
aq.row('wo', '  of which: bad debts written off incl. settlement losses, net of recoveries', h=[294.91, 594.65, 1279.90, 974.94])
aq.row('exc_cr', 'One-time legacy-book provision & write-off booked as exceptional (not in credit cost)',
       h=[223.75, 1473.26, 0, 0])
aq.row('cc_a', 'Credit cost / average AUM (%) - company basis', f='=[PL!cc]', fmt=PCT)
aq.row('cc_l', 'Credit cost / average gross loans (%)', f='=[PL!ccl]', fmt=PCT)

aq.section('3. Ind-AS Stage 1 / 2 / 3 (gross carrying and ECL, Rs Cr)', years=True, k='FY22A memo')
aq.row('s1g', 'Stage 1 - gross', h=[14417.84, 22161.96, 32395.19, 55388.02], k=9745.72)
aq.row('s2g', 'Stage 2 - gross', h=[867.68, 614.97, 623.53, 583.99], k=1140.08)
aq.row('s3g', 'Stage 3 - gross', h=[225.10, 268.45, 618.65, 818.38], k=372.20)
aq.row('s1p', 'Stage 1 - ECL', h=[102.26, 747.66, 434.97, 327.12], k=172.51)
aq.row('s2p', 'Stage 2 - ECL', h=[74.94, 118.72, 170.45, 110.78], k=179.36)
aq.row('s3p', 'Stage 3 - ECL', h=[103.97, 132.59, 336.99, 401.00], k=227.96)
aq.row('s1c', 'Stage 1 coverage (%)', hf='=[s1p]/[s1g]', kf='=[s1p]/[s1g]', fmt=PCT)
aq.row('s2c', 'Stage 2 coverage (%)', hf='=[s2p]/[s2g]', kf='=[s2p]/[s2g]', fmt=PCT)
aq.row('s2s', 'Stage 2 share of gross loans (%)', hf='=[s2g]/[gross]', kf='=[s2g]/[gross]', fmt=PCT)
aq.row('chk_net', 'Check: gross - ECL - balance-sheet net loans (rounding only)', hf='=ROUND([gross]-[ecl_tot]-[BS!loans],0)',
       kf='=ROUND([gross]-[ecl_tot]-[BS!loans],0)')

aq.section('4. NPA Movement (RBI disclosure, Rs Cr)', years=True, k='FY22A memo')
aq.row('m_open', 'Gross NPA - opening', h=[372.20, 225.10, 268.45, 618.65])
aq.row('m_add', 'Additions', h=[183.54, 210.60, 613.90, 757.44])
aq.row('m_red', 'Reductions (recoveries, upgrades, write-offs)', h=[330.64, 167.25, 263.70, 557.71])
aq.row('m_close', 'Gross NPA - closing', hf='=[m_open]+[m_add]-[m_red]', bold=True)
aq.row('m_slip', 'Gross additions / opening gross loans (%)', hf='=[m_add]/[gross@p]', fmt=PCT)
aq.row('m_chk', 'Check: closing - Stage 3 gross (rounding)', hf='=ROUND([m_close]-[s3g],0)')

aq.section('5. Sector-wise GNPA (% of sector exposure)')
aq.header(['Mar-25', 'Mar-26'], ['B', 'C'])
for key, lab, vals in [('sg_ag', 'Agriculture & allied', [7.47, 0]), ('sg_ind', 'Industry (MSME-led)', [0.82, 1.41]),
                       ('sg_srv', 'Services (incl. NBFCs)', [0.85, 0.38]), ('sg_veh', 'Personal: vehicle', [3.21, 4.22]),
                       ('sg_gold', 'Personal: gold', [0, 0.04]), ('sg_opl', 'Personal: other', [3.03, 1.57]),
                       ('sg_tot', 'Total', [1.84, 1.44])]:
    r = aq.row(key, lab)
    for c, v in zip(['B', 'C'], pc(vals)):
        aq.pending.append((r, c, v, PCT, False))
aq.note('The RBI movement table excludes accounts that turned NPA and were written off within the same year, so it understates '
        'gross slippage; bad-debt write-offs above are the better stress indicator. FY24A carries a Rs 1,298 Cr one-time '
        'provision on the legacy book (plus Rs 175 Cr write-off) below the operating line, which is why FY24A Stage-1 cover '
        'jumped to 3.4%. In FY25A new management cleaned up the short-tenor personal-loan book (credit cost Rs 1,553 Cr, '
        'loss year). Q2FY27: GNPA 1.20%, NNPA 0.61%, coverage 49.1%, Stage 2 0.94%, credit cost 2.19% of AUM; 6-month '
        'on-book 30+ dpd of recent cohorts 0.35% (ex gold).')

###############################################################################
# Capital Adequacy
###############################################################################
ca = Sheet('CA', 'CAPITAL ADEQUACY - RBI NBFC (UPPER / MIDDLE LAYER) DIRECTIONS (Rs Cr)')
ca.note('Only the capital ratios, perpetual debt and Tier II sub-debt are disclosed in the annual reports. Historical Tier I '
        'is therefore DERIVED (net worth - intangibles - deferred tax asset + perpetual debt) and risk-weighted assets are '
        'back-solved as derived Tier I / disclosed Tier I ratio. FY27E-30E: Tier I = net worth x Tier I / net worth ratio; '
        'RWA = total assets x risk density.')
ca.header(k='FY22A memo')
ca.section('1. Capital Base')
ca.row('pdi', 'Perpetual debt instruments (Tier I)', h=[78.74, 28.38, 28.48, 21.57], k=78.51)
ca.row('ded', 'Deductions: intangibles (incl. under development) + deferred tax asset', h=[64.69, 180.68, 232.32, 105.78],
       k=220.94)
ca.row('t1', 'Tier I capital (derived A / modelled E)', hf='=[BS!nw]-[ded]+[pdi]', kf='=[BS!nw]-[ded]+[pdi]',
       e='=[t1_nw]*[BS!nw]', bold=True)
ca.row('t1_nw', 'Tier I / accounting net worth (x)', hf='=[t1]/[BS!nw]', kf='=[t1]/[BS!nw]', e=[0.984, 0.986, 0.988, 0.988],
       fmt='0.000"x"')
ca.row('t2', 'Tier II capital', hf='=[t2r]*[rwa]', kf='=[t2r]*[rwa]', e='=[t2r]*[rwa]')
ca.row('t2_sub', '  memo: subordinated debt counted in Tier II (disclosed)', h=[106.84, 65.45, 23.84, 251.74], k=410.31)
ca.row('tc', 'Total capital', f='=[t1]+[t2]', kf='=[t1]+[t2]', bold=True)
ca.row('raise', 'Memo: equity raised in the year (gross)', hf='=[BS!a_raise]', e='=[BS!a_raise]')

ca.section('2. Risk-Weighted Assets', years=True, k='FY22A memo')
ca.row('ta', 'Total assets', f='=[BS!ta]', kf='=[BS!ta]')
ca.row('dens', 'Risk density: RWA / total assets (%)', hf='=[rwa]/[ta]', kf='=[rwa]/[ta]', e=pc([105.5, 104.0, 102.5, 101.5]),
       fmt=PCT)
ca.row('rwa', 'Risk-weighted assets', hf='=[t1]/[t1r_rep]', kf='=[t1]/[t1r_rep]', e='=[dens]*[ta]', bold=True)
ca.row('rwa_g', 'RWA growth (%)', f='=[rwa]/[rwa@p]-1', fmt=PCT)

ca.section('3. Ratios', years=True, k='FY22A memo')
ca.row('t1r', 'Tier I (%)', f='=[t1]/[rwa]', kf='=[t1]/[rwa]', fmt=PCT, bold=True)
ca.row('t2r', 'Tier II (%) - disclosed (A) / input (E)', h=pc([1.22, 1.52, 1.27, 0.93]), k=0.0245,
       e=pc([1.50, 1.55, 1.50, 1.45]), fmt=PCT)
ca.row('crar', 'CRAR - total capital adequacy (%)', f='=[t1r]+[t2r]', kf='=[t1r]+[t2r]', fmt=PCT, bold=True, shade=True)
ca.row('t1r_rep', 'Tier I ratio as reported', h=pc([37.69, 32.28, 21.67, 15.90]), k=0.4661, fmt=PCT)
ca.row('crar_rep', 'CRAR as reported', h=pc([38.91, 33.80, 22.94, 16.83]), k=0.4906, fmt=PCT)
ca.row('crar_min', 'Regulatory minimum CRAR', f='=0.15', fmt=PCT)
ca.row('raise_cum', 'Memo: cumulative equity raised from FY28E', e=['=0'] + ['=[raise_cum@p]+[raise]'] * 3)
ca.row('crar_xr', 'CRAR without the FY28E-FY29E raises (same balance sheet, %)', e='=([tc]-[raise_cum])/[rwa]', fmt=PCT)
ca.row('lev', 'Leverage: total assets / net worth (x)', f='=[ta]/[BS!nw]', kf='=[ta]/[BS!nw]', fmt=XR)
ca.row('de', 'Debt / equity (x)', f='=[BS!borr_tot]/[BS!nw]', kf='=[BS!borr_tot]/[BS!nw]', fmt=XR)
ca.note('CRAR fell from 38.9% (Mar-23) to 16.8% (Mar-26) as AUM nearly quadrupled; the Apr-2026 QIP lifted it to 19.46% '
        '(Jun-26) and it was 18.68% (Tier I 17.15%) at Sep-26 with LCR of 194%. At the modelled 27-44% growth the book '
        'consumes capital faster than retained earnings replace it: the model assumes Rs 3,000 Cr in each of FY28E '
        'and FY29E. The "without raises" row shows what CRAR would be on the same balance sheet without them.')

###############################################################################
# Quarterly (formula-driven, Rs Cr)
###############################################################################
qt = Sheet('QT', 'QUARTERLY TREND - Q1FY26 to Q2FY27 (Rs Cr)', width_a=66, col_w=12)
QX = ['H', 'I', 'J', 'K', 'L']
qt.ws['A2'] = ('Statutory standalone P&L from the quarterly results filings; balance sheet, stage table and operating data '
               'from the investor presentations. Blue = typed input; black = formula. n.d. = not disclosed.')
qt.ws['A2'].font = F('note')
qt.r = 3
qt.header(QL + ['QoQ', 'YoY', 'H1FY26', 'H1FY27', 'H1 YoY'], QC + QX, first='Rs Cr unless stated')
qt.ws.freeze_panes = 'B4'
QFLOW = []


def qin(key, label, vals, fmt=NUM, bold=False, shade=False, change=None, h1=None):
    """change: 'g' growth, 'bp' basis-point change, None; h1: 'sum' | 'last' | None."""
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


qt.section('1. Statement of Profit & Loss (statutory)')
qin('int_inc', 'Interest income', [1185.34, 1402.23, 1659.65, 1893.59, 2118.40, 2415.54], bold=True, change='g', h1='sum')
qin('rent', 'Rental income', [3.13, 2.77, 1.58, 1.03, 1.64, 0.95], change='g', h1='sum')
qin('fee', 'Fees & commission income', [62.82, 102.45, 115.73, 138.75, 158.81, 207.47], change='g', h1='sum')
qin('fv', 'Net gain on fair value changes', [0, 0.03, 0, 4.25, 0.44, 0.54], h1='sum')
qin('da', 'Net gain on derecognition (direct assignment)', [62.68, 34.82, 41.46, 77.87, 50.93, 0], change='g', h1='sum')
qf('rev', 'Revenue from operations', '=[int_inc]+[rent]+[fee]+[fv]+[da]', bold=True, change='g', h1='sum')
qin('oi', 'Other income', [0.04, 0.47, 0.06, 4.90, 6.70, 0.34], h1='sum')
qf('ti', 'Total income', '=[rev]+[oi]', bold=True, shade=True, change='g', h1='sum')
qin('fc', 'Finance costs', [546.09, 637.81, 738.71, 844.06, 921.65, 1035.45], change='g', h1='sum')
qin('derl', 'Net loss on derecognition (NPA sale)', [0, 30.00, 32.05, 43.74, 19.76, 29.33], h1='sum')
qin('imp', 'Impairment on financial instruments', [241.08, 257.67, 295.47, 309.91, 353.57, 346.37], change='g', h1='sum')
qin('emp', 'Employee benefits expense', [213.16, 256.36, 284.94, 263.08, 293.83, 301.50], change='g', h1='sum')
qin('dep', 'Depreciation & amortisation', [22.04, 22.47, 24.10, 25.53, 30.40, 34.50], change='g', h1='sum')
qin('oe', 'Other expenses', [208.20, 239.57, 243.00, 293.00, 306.45, 376.39], change='g', h1='sum')
qf('texp', 'Total expenses', '=[fc]+[derl]+[imp]+[emp]+[dep]+[oe]', bold=True, change='g', h1='sum')
qf('pbt', 'Profit before tax', '=[ti]-[texp]', bold=True, shade=True, change='g', h1='sum')
qin('tax_c', 'Current tax (incl. earlier periods)', [13.28, 15.73, 31.85, -3.53, 114.52, 139.81], h1='sum')
qin('tax_d', 'Deferred tax', [7.56, 8.96, 18.14, 89.81, -10.97, -13.36], h1='sum')
qf('tax', 'Total tax expense', '=[tax_c]+[tax_d]', change='g', h1='sum')
qf('pat', 'Profit after tax', '=[pbt]-[tax]', bold=True, shade=True, change='g', h1='sum')
qin('pat_rep', 'PAT as reported', [62.60, 74.20, 150.22, 254.79, 307.71, 374.85], h1='sum')
qf('chk_pat', 'CHECK: computed PAT - reported', '=ROUND([pat]-[pat_rep],1)', h1='sum')
qin('oci', 'Other comprehensive income', [-16.04, 8.76, -0.25, 32.23, -7.38, 24.85], h1='sum')
qf('tci', 'Total comprehensive income', '=[pat]+[oci]', change='g', h1='sum')
qin('eps', 'EPS - basic (Rs, not annualised)', [0.81, 0.95, 1.86, 3.15, 3.55, 4.27], change='g', h1='sum')

qt.section('2. Operating Profit Build (statutory)')
qf('nii', 'NII (interest income - finance costs)', '=[int_inc]-[fc]', bold=True, shade=True, change='g', h1='sum')
qf('nonint', 'Non-interest & other income', '=[rent]+[fee]+[fv]+[da]+[oi]', change='g', h1='sum')
qf('nti', 'Net total income', '=[nii]+[nonint]', bold=True, change='g', h1='sum')
qf('opex', 'Operating expenses (employee + D&A + other)', '=[emp]+[dep]+[oe]', change='g', h1='sum')
qf('ppop', 'Pre-provision operating profit', '=[nti]-[opex]', bold=True, shade=True, change='g', h1='sum')
qf('cred', 'Credit cost (impairment + NPA-sale loss)', '=[imp]+[derl]', change='g', h1='sum')

qt.section('3. Company-Basis P&L (investor presentation, rounded)')
qin('co_ii', 'Total interest income', [1185, 1402, 1660, 1894, 2118, 2416], fmt=NUM0, change='g', h1='sum')
qin('co_ie', 'Interest expense', [546, 638, 739, 844, 922, 1035], fmt=NUM0, change='g', h1='sum')
qin('co_nii', 'Net interest income', [639, 764, 921, 1050, 1197, 1380], fmt=NUM0, bold=True, change='g', h1='sum')
qin('co_xs', 'Cross-sell income', [35, 68, 70, 72, 91, 118], fmt=NUM0, change='g', h1='sum')
qin('co_sv', 'Servicing income', [31, 37, 47, 67, 70, 91], fmt=NUM0, change='g', h1='sum')
qin('co_ot', 'Other income', [0, 0, 0, 9, 7, 0], fmt=NUM0, h1='sum')
qin('co_da', 'Gain on derecognition', [63, 35, 41, 78, 51, 0], fmt=NUM0, h1='sum')
qin('co_nti', 'NII including fees and other income', [768, 905, 1080, 1276, 1415, 1589], fmt=NUM0, bold=True,
    change='g', h1='sum')
qin('co_opex', 'Operating expenses', [443, 518, 552, 582, 631, 712], fmt=NUM0, change='g', h1='sum')
qin('co_ppop', 'Pre-provision operating profit', [325, 387, 528, 695, 785, 877], fmt=NUM0, bold=True, change='g', h1='sum')
qin('co_cc', 'Credit cost', [241, 288, 328, 354, 373, 376], fmt=NUM0, change='g', h1='sum')
qf('co_chk', 'CHECK: company PPOP - credit cost - statutory PBT (rounding)', '=ROUND([co_ppop]-[co_cc]-[pbt],0)',
   fmt=NUM0, h1='sum')

qt.section('4. Mix, Margins & Efficiency (computed, annualised)')
qf('nonint_nti', 'Non-interest income / net total income', '=[nonint]/[nti]', fmt=PCT, change='bp')
qf('cti', 'Cost to income', '=[opex]/[nti]', fmt=PCT, change='bp')
qf('etr', 'Effective tax rate', '=[tax]/[pbt]', fmt=PCT, change='bp')
qf('yl', 'Interest income / average net loans', '=[int_inc]*4/AVERAGE([loans@p],[loans])', fmt=PCT, change='bp', cols=QC[1:])
qf('cb', 'Finance costs / average borrowings', '=[fc]*4/AVERAGE([bor@p],[bor])', fmt=PCT, change='bp', cols=QC[1:])
qf('sprd', 'Spread', '=[yl]-[cb]', fmt=PCT, change='bp', cols=QC[1:])
qf('nimta', 'NII / average total assets', '=[nii]*4/AVERAGE([ta@p],[ta])', fmt=PCT, change='bp', cols=QC[1:])
qf('opaum', 'Opex / average AUM (two-point)', '=[opex]*4/AVERAGE([aum@p],[aum])', fmt=PCT, change='bp', cols=QC[1:])
qf('ccaum', 'Credit cost / average AUM (two-point)', '=[cred]*4/AVERAGE([aum@p],[aum])', fmt=PCT, change='bp', cols=QC[1:])
qf('roa', 'RoA (computed)', '=[pat]*4/AVERAGE([ta@p],[ta])', fmt=PCT, bold=True, change='bp', cols=QC[1:])
qf('roe', 'RoE (computed)', '=[pat]*4/AVERAGE([nw@p],[nw])', fmt=PCT, bold=True, change='bp', cols=QC[1:])

qt.section('5. Company-Reported Ratios')
for key, lab, vals in [
    ('r_nim', 'NIM including fees and other income', [None, 8.40, None, 9.05, 9.10, 9.26]),
    ('r_yld', 'Portfolio yield (Q1FY27 derived: Q2 less ~45 bp)', [None, None, None, None, 13.63, 14.08]),
    ('r_cob', 'Cost of borrowing', [8.04, 7.69, 7.65, 7.63, 7.72, 7.76]),
    ('r_opa', 'Opex to average AUM', [4.80, 4.81, 4.41, 4.13, 4.06, 4.15]),
    ('r_cti', 'Cost to income', [57.7, 57.3, 51.1, 45.6, 44.6, 44.8]),
    ('r_cc', 'Credit cost to average AUM', [2.61, 2.67, 2.62, 2.51, 2.40, 2.19]),
    ('r_roa', 'Return on assets', [0.68, 0.69, 1.20, 1.81, 1.98, 2.18]),
    ('r_sec', 'Secured share of on-book loans', [57, 56, 56, 54, 53, 52]),
    ('r_new', 'New products, % of disbursements', [None, None, 20, 24, 26, 28]),
]:
    qin(key, lab, pc(vals), fmt=PCT, change='bp', bold=key in ('r_roa', 'r_cc'))

qt.section('6. Balance Sheet (quarter-end, presentation basis)')
qin('cash', 'Cash & bank balances', [17, 126, 306, 294, 268, 224], fmt=NUM0, change='g', h1='last')
qin('rec', 'Receivables', [28, 40, 42, 38, 44, 71], fmt=NUM0, h1='last')
qin('loans', 'Loans (net)', [37863, 43910, 51107, 55951, 62139, 69563], fmt=NUM0, bold=True, change='g', h1='last')
qin('inv', 'Investments', [1004, 1656, 1456, 2490, 814, 3078], fmt=NUM0, change='g', h1='last')
qin('ofa', 'Other financial assets', [222, 345, 406, 677, 641, 700], fmt=NUM0, h1='last')
qin('nfa', 'Non-financial assets', [777, 832, 817, 770, 767, 897], fmt=NUM0, h1='last')
qf('ta', 'Total assets', '=[cash]+[rec]+[loans]+[inv]+[ofa]+[nfa]', fmt=NUM0, bold=True, shade=True, change='g', h1='last')
qin('bor', 'Borrowings', [30533, 35717, 42498, 48098, 49866, 58865], fmt=NUM0, bold=True, change='g', h1='last')
qin('oli', 'Other liabilities', [1165, 1369, 1639, 1825, 1747, 1965], fmt=NUM0, h1='last')
qin('shc', 'Share capital', [155, 161, 162, 162, 175, 176], fmt=NUM0, h1='last')
qin('res', 'Reserves & surplus', [8058, 9661, 9834, 10136, 12885, 13527], fmt=NUM0, change='g', h1='last')
qf('nw', 'Net worth', '=[shc]+[res]', fmt=NUM0, bold=True, change='g', h1='last')
qf('tle', 'Total liabilities & equity', '=[bor]+[oli]+[nw]', fmt=NUM0, bold=True, shade=True, change='g', h1='last')
qf('chk_bs', 'CHECK: assets - liabilities & equity (rounding)', '=ROUND([ta]-[tle],0)', fmt=NUM0, h1='last')
qf('de', 'Debt / equity (x)', '=[bor]/[nw]', fmt=XR, h1='last')
qf('bvps', 'Book value per share (Rs; share capital / FV 2)', '=[nw]/([shc]/2)', change='g', h1='last')

qt.section('7. AUM by Product & Business Volumes')
qin('aum', 'Total AUM', [41273, 47701, 55017, 60348, 67054, 74008], fmt=NUM0, bold=True, shade=True, change='g', h1='last')
PROD = [('p_lap', 'Loan against property', [15077, 16935, 18965, 20013]),
        ('p_inst', 'Instant consumer loan', [9805, 11197, 12973, 15168]),
        ('p_mid', 'Mid-market & NBFC lending', [9406, 9245, 9858, 11142]),
        ('p_bl', 'Business loan', [7233, 7303, 7295, 7303]),
        ('p_pl', 'Prime personal loan', [4031, 4802, 5793, 6662]),
        ('p_poc', 'Pre-owned car', [5350, 5392, 5309, 5096]),
        ('p_gold', 'Gold loan', [658, 1299, 1825, 2355]),
        ('p_edu', 'Education loan', [618, 876, 1295, 1915]),
        ('p_cv', 'Commercial vehicle', [609, 939, 1171, 1459]),
        ('p_cd', 'Consumer durable', [316, 382, 580, 859]),
        ('p_mach', 'Machinery & medical equipment', [663, 783, 827, 883]),
        ('p_prof', 'Professional loan', [762, 787, 810, 790]),
        ('p_shop', 'Shopkeeper loan', [1, 1, 1, 1])]
for key, lab, vals in PROD:
    qin(key, '  ' + lab, [None, None] + vals, fmt=NUM0, change='g', h1='last')
qf('p_oth', '  Others / discontinued (balance)', '=[aum]-' + '-'.join(f'[{p[0]}]' for p in PROD), fmt=NUM0,
   h1='last', cols=QC[2:])
qin('gbr', 'Gold-loan branches (nos.)', [80, 160, None, 400, 460, 550], fmt=NUM0, change='g', h1='last')
qin('m_pl', 'Prime PL disbursement, monthly average', [None, None, None, 440, 537, 577], fmt=NUM0, change='g')
qin('q_gold', 'Gold-loan disbursement in the quarter', [None, None, None, 819, 875, 1066], fmt=NUM0, change='g')
qin('q_cd', 'Consumer-durable disbursement in the quarter', [None, None, None, 246, 433, 606], fmt=NUM0, change='g')
qin('m_cv', 'Commercial-vehicle disbursement, monthly average', [None, None, None, 124, 97, 127], fmt=NUM0, change='g')
qin('m_edu', 'Education-loan disbursement, monthly average', [None, None, None, 92, 144, 218], fmt=NUM0, change='g')
qf('new_d', 'New-product disbursement in the quarter (derived)', '=[m_pl]*3+[q_gold]+[q_cd]+[m_cv]*3+[m_edu]*3', fmt=NUM0,
   change='g', h1='sum', cols=QC[3:])
qf('imp_d', 'Implied total disbursement (derived: new-product / its share)', '=[new_d]/[r_new]', fmt=NUM0, bold=True,
   change='g', h1=None, cols=QC[3:])

qt.section('8. Asset Quality - Ind-AS Stages')
qin('s1', 'Stage 1 - gross', [37440, 43443, 50576, 55397, 61523, 69010], fmt=NUM0, change='g', h1='last')
qin('s2', 'Stage 2 - gross', [628, 577, 575, 584, 650, 661], fmt=NUM0, change='g', h1='last')
qin('s3', 'Stage 3 - gross (GNPA)', [712, 711, 785, 818, 863, 845], fmt=NUM0, bold=True, change='g', h1='last')
qf('gross', 'Gross loans', '=[s1]+[s2]+[s3]', fmt=NUM0, bold=True, change='g', h1='last')
qin('nnpa', 'Net Stage 3 (NNPA)', [328, 358, 410, 417, 439, 430], fmt=NUM0, change='g', h1='last')
qin('s1c', 'Stage 1 coverage', pc([1.0, 0.73, 0.61, 0.59, 0.57, 0.63]), fmt=PCT, change='bp', h1='last')
qin('s2c', 'Stage 2 coverage', pc([23.7, 23.63, 22.92, 18.97, 17.90, 14.61]), fmt=PCT, change='bp', h1='last')
qf('pcr3', 'Stage-3 coverage', '=1-[nnpa]/[s3]', fmt=PCT, change='bp', h1='last')
qf('gnpa_p', 'GNPA - Stage 3 / gross loans', '=[s3]/[gross]', fmt=PCT, bold=True, shade=True, change='bp', h1='last')
qf('nnpa_p', 'NNPA - net Stage 3 / (gross loans - Stage 3 ECL)', '=[nnpa]/([gross]-([s3]-[nnpa]))', fmt=PCT, bold=True,
   change='bp', h1='last')
qf('s2_p', 'Stage 2 / gross loans', '=[s2]/[gross]', fmt=PCT, change='bp', h1='last')
qf('ecl', 'Total ECL on loans (derived)', '=[s1c]*[s1]+[s2c]*[s2]+([s3]-[nnpa])', fmt=NUM0, change='g', h1='last')
qf('chk_loans', 'CHECK: gross - ECL - balance-sheet loans (rounding)', '=ROUND([gross]-[ecl]-[loans],0)', fmt=NUM0, h1='last')

qt.section('9. Capital & Liquidity')
qin('crar', 'CRAR', pc([20.55, 20.85, 18.17, 16.83, 19.46, 18.68]), fmt=PCT, bold=True, change='bp', h1='last')
qin('t1', 'Tier I', pc([None, None, None, 15.90, 18.37, 17.15]), fmt=PCT, change='bp', h1='last')
qin('lcr', 'Liquidity coverage ratio', pc([None, None, None, None, None, 194]), fmt=PCT)
qin('liq', 'Liquidity (cash, equivalents + undrawn bank lines)', [None, None, None, None, None, 6526], fmt=NUM0)
qt.note('Q1FY27 includes the Rs 2,500 Cr QIP (13-Apr-2026). Jun-25 balance sheet is the restated comparative from the '
        'Q1FY27 presentation. Stage amounts less derived ECL sit within Rs 15 Cr of balance-sheet loans; the presentation '
        'does not reconcile the residual. '
        'Q4FY26 current tax is net of a credit. Company ratios use daily or monthly averages and differ from the two-point '
        'computed ratios above.')

for r, change, h1, fmt, bold, shade, have in QFLOW:
    def put(col, formula, nf):
        c = qt.ws[f'{col}{r}']
        c.value = formula
        c.font = F('x', bold)
        c.number_format = nf
        if shade:
            c.fill = FILL_KEY
    bpf = '#,##0" bp";-#,##0" bp";"0 bp"'
    if change == 'g':
        if have[5] and have[4]:
            put('H', f'=IFERROR(G{r}/F{r}-1,"n/m")', PCT)
        if have[5] and have[1]:
            put('I', f'=IFERROR(G{r}/C{r}-1,"n/m")', PCT)
    elif change == 'bp':
        if have[5] and have[4]:
            put('H', f'=ROUND((G{r}-F{r})*10000,0)', bpf)
        if have[5] and have[1]:
            put('I', f'=ROUND((G{r}-C{r})*10000,0)', bpf)
    if h1 == 'sum' and all(have[i] for i in (0, 1, 4, 5)):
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
            put('L', f'=ROUND((K{r}-J{r})*10000,0)', bpf)
for col in QX:
    qt.ws.column_dimensions[col].width = 11

###############################################################################
# Ratios (Rs Mn)
###############################################################################
rt = Sheet('RT', 'POONAWALLA FINCORP - RATIO ANALYSIS (STANDALONE)')
rt.ws['A3'] = 'CMP (Rs)'
rt.ws['A3'].font = F('x', True)
rt.ws['B3'] = EXISTING_CMP if EXISTING_CMP is not None else 517.40
rt.ws['B3'].font = F('input', True)
rt.ws['B3'].number_format = NUM
rt.ws['C3'] = '<- manual: NSE close 24-Nov-2026 (Rs 517.40); update with a live quote'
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
mn('nonint', 'Non-interest & other income', 'PL!nonint')
mn('nti', 'Net total income', 'PL!nti', True)
mn('opex', 'Total operating expenditure', 'PL!opex')
mn('ppop', 'Pre-provisioning operating profit', 'PL!ppop', True)
mn('imp', 'Credit cost (incl. NPA-sale losses)', 'PL!cred')
mn('exc', 'Exceptional items: gain / (charge)', 'PL!exc')
mn('pbt', 'Profit before tax', 'PL!pbt')
mn('tax', 'Tax', 'PL!tax')
mn('pat', 'Profit after tax', 'PL!pat', True)

rtsec('Balance Sheet (Rs Mn)')
mn('esc', 'Equity capital', 'BS!esc')
mn('oeq', 'Reserves & other equity', 'BS!oth_eq')
mn('nw', 'Net worth', 'BS!nw', True)
mn('borr', 'Total borrowings', 'BS!borr_tot')
rt.row('othl', 'Lease & other liabilities', f='=([BS!lease]+[BS!oth_l])*10', kf='=([BS!lease]+[BS!oth_l])*10')
mn('tl', 'Total liabilities & equity', 'BS!tl', True)
mn('loans', 'Advances (net)', 'BS!loans')
mn('inv', 'Investments', 'BS!inv')
mn('fa', 'Fixed assets', 'BS!fa')
rt.row('otha', 'Tax, held-for-sale & other assets', f='=([BS!taxa]+[BS!oth_a]+[BS!ahfs])*10',
       kf='=([BS!taxa]+[BS!oth_a]+[BS!ahfs])*10')
mn('cash', 'Cash & bank balances', 'BS!cash')
mn('ta', 'Total assets', 'BS!ta', True)
mn('aum', 'Memo: AUM', 'DA!aum', True)

rtsec('Growth Matrix (%, YoY)')
for key, label in [('int', 'Interest income'), ('fc', 'Finance costs'), ('nii', 'Net interest income'),
                   ('nonint', 'Non-interest income'), ('nti', 'Net total income'), ('opex', 'Operating expenditure'),
                   ('ppop', 'PPOP'), ('imp', 'Credit cost'), ('pbt', 'PBT'), ('pat', 'PAT'), ('nw', 'Net worth'),
                   ('borr', 'Borrowings'), ('loans', 'Advances'), ('ta', 'Total assets'), ('aum', 'AUM')]:
    rt.row('g_' + key, label + ' growth', f=f'=IF([{key}@p]>0,[{key}]/[{key}@p]-1,"n/m")', fmt=PCT)

rtsec('Asset Quality')
rt.row('gnpa', 'Gross Stage 3 / GNPA (%)', f='=[AQ!gnpa_p]', kf='=[AQ!gnpa_p]', fmt=PCT)
rt.row('nnpa', 'Net Stage 3 / NNPA (%)', f='=[AQ!nnpa_p]', kf='=[AQ!nnpa_p]', fmt=PCT)
rt.row('pcr', 'Stage-3 provision coverage (%)', f='=[AQ!pcr]', kf='=[AQ!pcr]', fmt=PCT)
rt.row('cc', 'Credit cost (%, of average AUM)', f='=[PL!cc]', fmt=PCT)
rt.row('ccl', 'Credit cost (%, of average gross loans)', f='=[PL!ccl]', fmt=PCT)

rtsec('Yields, Costs & Margins')
rt.row('yld', 'Yield on average net loans (%, interest on loans)', f='=[SP!yld]', fmt=PCT)
rt.row('cof', 'Cost of borrowings (%, finance costs / average borrowings)', f='=[SP!cof]', fmt=PCT)
rt.row('spr', 'Spread (%)', f='=[yld]-[cof]', fmt=PCT, bold=True)
rt.row('nim', 'NIM (%) = NII / average interest-earning assets (loans + investments + cash)',
       f='=[nii]/AVERAGE(([loans@p]+[inv@p]+[cash@p]),([loans]+[inv]+[cash]))', fmt=PCT)
rt.row('nimf', 'NIM incl. fees (%) = net total income / average net loans', f='=[SP!nimf]', fmt=PCT)
rt.row('niita', 'NII / average total assets (%)', f='=[nii]/AVERAGE([ta@p],[ta])', fmt=PCT)
rt.row('ntita', 'Net total income / average total assets (%)', f='=[nti]/AVERAGE([ta@p],[ta])', fmt=PCT)

rtsec('Operating, Leverage & Capital')
rt.row('cti', 'Cost to income (%)', f='=[PL!cti]', fmt=PCT)
rt.row('opaum', 'Opex / average AUM (%)', f='=[PL!opaum]', fmt=PCT)
rt.row('opa', 'Opex / average total assets (%)', f='=[PL!opa]', fmt=PCT)
rt.row('feeshare', 'Non-interest income / net total income (%)', f='=[nonint]/[nti]', fmt=PCT)
rt.row('de', 'Debt-equity (x)', f='=[borr]/[nw]', kf='=[borr]/[nw]', fmt=XR)
rt.row('lev', 'Leverage: total assets / net worth (x)', f='=[ta]/[nw]', kf='=[ta]/[nw]', fmt=XR)
rt.row('crar', 'CRAR (%)', f='=[CA!crar]', kf='=[CA!crar]', fmt=PCT)
rt.row('t1', 'Tier I (%)', f='=[CA!t1r]', kf='=[CA!t1r]', fmt=PCT)
rt.row('dens', 'RWA / total assets (%)', f='=[CA!dens]', kf='=[CA!dens]', fmt=PCT)

rtsec('Valuation Table')
rt.row('v_pat', 'Net profit (Rs Mn)', f='=[pat]', bold=True)
rt.row('v_sh', 'Shares on balance sheet (Mn, FV Rs 2)', f='=[BS!shares]*10', kf='=[BS!shares]*10')
rt.row('v_eps', 'EPS (Rs)', f='=[PL!eps]', bold=True)
rt.row('v_epsg', 'EPS growth (%)', f='=IF(N([PL!eps@p])>0,[v_eps]/[PL!eps@p]-1,"n/m")', fmt=PCT)
rt.row('v_pe', 'P/E (x)', f='=IF([v_eps]>0,$B$3/[v_eps],"n.m.")', fmt=XR)
rt.row('v_bv', 'Book value per share (Rs)', f='=[nw]/[v_sh]', kf='=[nw]/[v_sh]')
rt.row('v_pbv', 'P/BV (x)', f='=$B$3/[v_bv]', fmt=XR)
rt.row('v_abv', 'Adjusted BV per share (Rs) = (net worth - net Stage 3) / shares', f='=([nw]-[AQ!nnpa]*10)/[v_sh]',
       kf='=([nw]-[AQ!nnpa]*10)/[v_sh]')
rt.row('v_pabv', 'P/ABV (x)', f='=$B$3/[v_abv]', fmt=XR)
rt.row('v_roaa', 'RoAA (%)', f='=[pat]/AVERAGE([ta@p],[ta])', fmt=PCT, bold=True, shade=True)
rt.row('v_roae', 'RoAE (%)', f='=[pat]/AVERAGE([nw@p],[nw])', fmt=PCT, bold=True, shade=True)
rt.row('v_roae_x', 'RoAE excluding exceptional items, tax-effected at the reported rate (%)',
       f='=([PL!pbtx]*(1-IF([PL!exc]=0,[PL!etr],0.252))*10)/AVERAGE([nw@p],[nw])', fmt=PCT)
rt.row('v_dps', 'Dividend per share (Rs)', f='=[PL!dps]')
rt.row('v_dy', 'Dividend yield (%)', f='=[v_dps]/$B$3', fmt=PCT)
rt.note('EPS: reported basic for actuals; PAT / weighted shares for forecasts. FY24A PAT includes a Rs 1,221 Cr net '
        'exceptional gain (sale of the housing subsidiary less legacy-book provisions) and FY25A is a loss year after the '
        'portfolio clean-up, so FY24A-25A multiples and growth rates are not meaningful.')

rtsec('Du Pont Decomposition (% of average total assets)')


def dp(key, label, src, bold=False):
    rt.row(key, label, f=f'=[{src}]/AVERAGE([ta@p],[ta])', fmt=PCT, bold=bold)


dp('d_int', 'Interest income', 'int')
dp('d_fc', 'Less: finance costs', 'fc')
rt.row('d_nii', 'Net interest margin', f='=[d_int]-[d_fc]', fmt=PCT)
dp('d_oth', 'Add: non-interest & other income', 'nonint')
dp('d_opex', 'Less: operating expenses', 'opex')
dp('d_imp', 'Less: credit cost', 'imp')
dp('d_exc', 'Add: exceptional items', 'exc')
rt.row('d_pbt', 'PBT margin', f='=[d_nii]+[d_oth]-[d_opex]-[d_imp]+[d_exc]', fmt=PCT)
dp('d_tax', 'Less: tax', 'tax')
rt.row('d_roa', 'RoAA', f='=[d_pbt]-[d_tax]', fmt=PCT, bold=True)
rt.row('d_lev', 'Equity multiplier (average assets / average net worth)',
       f='=AVERAGE([ta@p],[ta])/AVERAGE([nw@p],[nw])', fmt=XR)
rt.row('d_roe', 'RoAE = RoAA x multiplier', f='=[d_roa]*[d_lev]', fmt=PCT, bold=True, shade=True)

###############################################################################
# Executive Summary
###############################################################################
es = Sheet('ES', 'POONAWALLA FINCORP LTD - FINANCIAL MODEL - EXECUTIVE SUMMARY')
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
es.note('Non-deposit-taking NBFC (NSE: POONAWALLA / BSE: 524000), formerly Magma Fincorp. Standalone Ind-AS model, Rs Crore '
        '(Ratios tab Rs Mn). FY23A-FY26A audited; FY27E-FY30E rebased to H1FY27 actuals and the Q2FY27 earnings-call '
        'guidance (09-Oct-2026). Sources are listed in POONAWALLA_Financial_Data_Extract.md.')
es.section('1. Company Snapshot')
textrow('Business', 'Consumer and MSME lender promoted by the Cyrus Poonawalla group through Rising Sun Holdings (59.0% at '
        'Sep-26). Loan against property 27%, instant and prime personal loans 30%, mid-market and business loans 25%, '
        'plus pre-owned car and new lines (gold, education, consumer durable, commercial vehicle). On-book secured share '
        '52%. 550 gold-loan branches (Sep-26). One reportable segment.')
textrow('Transformation', 'May-21 acquisition and rename; housing subsidiary sold Jul-23; new MD & CEO (Arvind Kapil) in '
        'FY25 with a portfolio clean-up (FY25A loss Rs 98 Cr); FY26A relaunch with six new products.')
textrow('Scale & growth', 'AUM Rs 60,348 Cr at Mar-26 (+69.4%) and Rs 74,008 Cr at Sep-26 (+55.1%); Mar-26 AUM was 3.7x Mar-23.')
textrow('Profitability', 'FY26A PAT Rs 542 Cr, RoA 1.1% for the year (1.81% in Q4). H1FY27 PAT Rs 683 Cr; Q2FY27 PAT Rs 375 '
        'Cr, RoA 2.18%, NIM incl. fees 9.26%, opex/AUM 4.15%, credit cost 2.19%, cost to income 44.8%.')
textrow('Asset quality', 'GNPA 1.20% and NNPA 0.61% at Sep-26 (Mar-26: 1.44% / 0.74%); Stage-3 coverage 49%; Stage 2 0.94%.')
textrow('Capital & funding', 'CRAR 18.68% (Tier I 17.15%) at Sep-26 after the Rs 2,500 Cr QIP of Apr-26. Borrowings Rs '
        '58,865 Cr: banks 62%, NCDs 30%, term loans 53%; cost of borrowing 7.76%; LCR 194%; AAA (Stable) from CRISIL and '
        'CARE.')

es.section('2. Management Guidance (calls of 17-Jul-2026 and 09-Oct-2026)')
textrow('Growth', '35-40% AUM CAGR over the next couple of years; aspiration of 5-6x AUM in five years from Mar-25. About '
        '400 gold-loan branches to be added in FY27.')
textrow('Returns', 'Exit RoA of 3.0-3.5% by June 2028 from core spread, operating leverage and credit cost together.')
textrow('Costs & credit', 'Opex/AUM to fall structurally with 10-25 bp quarterly swings; credit cost to keep improving over '
        'the next one to two years; recent-cohort 6-month 30+ dpd 0.35%.')
textrow('Capital', 'The Apr-26 QIP is sufficient for four to five quarters.')
textrow('Regulatory watch', 'Proposed insurance-commission rules: management expects to absorb any impact through spreads '
        'and operating leverage.')

es.section("3. Model Output (live-linked)", years=True, k='FY22A memo')


def out(key, label, src, fmt=NUM, bold=False):
    es.row(key, label, f=f'=[{src}]', fmt=fmt, bold=bold)


out('aum', 'AUM (Rs Cr)', 'DA!aum', NUM0, True)
out('aumg', 'AUM growth', 'DA!aum_g', PCT)
out('loans', 'Net loans (Rs Cr)', 'BS!loans', NUM0)
out('nii', 'Net interest income (Rs Cr)', 'PL!nii')
out('nti', 'Net total income (Rs Cr)', 'PL!nti')
out('opex', 'Operating expenses (Rs Cr)', 'PL!opex')
out('ppop', 'PPOP (Rs Cr)', 'PL!ppop')
out('cred', 'Credit cost (Rs Cr)', 'PL!cred')
out('pat', 'PAT (Rs Cr)', 'PL!pat', NUM, True)
out('patg', 'PAT growth', 'PL!pat_g', PCT)
out('nw', 'Net worth (Rs Cr)', 'BS!nw', NUM0)
out('yld', 'Yield on average net loans', 'SP!yld', PCT)
out('cof', 'Cost of borrowings', 'SP!cof', PCT)
out('nimf', 'NIM incl. fees (on average net loans)', 'SP!nimf', PCT)
out('opaum', 'Opex / average AUM', 'PL!opaum', PCT)
out('cti', 'Cost to income', 'PL!cti', PCT)
out('cc', 'Credit cost / average AUM', 'PL!cc', PCT)
out('gnpa', 'GNPA', 'AQ!gnpa_p', PCT)
out('nnpa', 'NNPA', 'AQ!nnpa_p', PCT)
out('roa', 'RoAA', 'RT!v_roaa', PCT, True)
out('roe', 'RoAE', 'RT!v_roae', PCT, True)
out('crar', 'CRAR', 'CA!crar', PCT)
out('raise', 'Equity raised (Rs Cr)', 'BS!a_raise', NUM0)
out('eps', 'EPS (Rs)', 'RT!v_eps', NUM, True)
out('bvps', 'Book value per share (Rs)', 'RT!v_bv')
out('pe', 'P/E at CMP (x)', 'RT!v_pe', XR)
out('pbv', 'P/BV at CMP (x)', 'RT!v_pbv', XR)
es.row('chk', 'Balance-sheet CHECK (0 = ties)', f='=[BS!chk]')

es.section('4. Key Judgements & Risks')
textrow('Returns vs guidance', 'The model reaches a full-year RoAA of about 2.9% in FY29E-30E, just below the low '
        'end of the 3.0-3.5% exit target for June 2028. Delivery needs opex/AUM near 3.1-3.3% and credit cost near 1.7%.')
textrow('Seasoning risk', 'AUM nearly quadrupled in three years and much of the book is young; management cites benign '
        'early-vintage data, but FY25A shows how fast an unsecured book can turn. Every 25 bp of extra credit cost on FY28E '
        'average AUM is about Rs 250 Cr pre-tax.')
textrow('Capital', 'Growth of 27-44% cannot be self-funded: the model assumes Rs 3,000 Cr in each of FY28E and FY29E. '
        'RoAE builds only from ~13% (FY27E) to ~17% (FY30E) as equity is added ahead of earnings.')
textrow('Funding & rates', 'About half of borrowings are bank term loans; the model passes ~20 bp of higher funding cost '
        'into FY28E and assumes it is more than recovered through yield.')
textrow('Fee regulation', 'Insurance commission (Rs 129 Cr in FY26A) is cut 40% from FY28E.')

es.section('5. Tab Map')
for name, desc in [
    ('Ratios', 'Rs Mn P&L and balance sheet, growth, asset quality, margins, valuation (CMP in B3), Du Pont.'),
    ('Segment Profile', 'Product mix, live yield and cost-of-funds builds, borrowing mix and product card.'),
    ('PL / BS', 'Audited FY23A-26A (FY22A memo) and FY27E-30E forecast with driver blocks; cash is the balancing item.'),
    ('Disbursement-AUM', 'AUM build by product group, on-book / off-book split, disbursements, branches and productivity.'),
    ('Quarterly', 'Q1FY26-Q2FY27 in detail with QoQ, YoY, H1 comparison and check rows.'),
    ('Asset Quality', 'GNPA / NNPA / coverage, credit cost, stage table, NPA movement and sector GNPA.'),
    ('Capital Adequacy', 'Derived Tier I / RWA, disclosed ratios and forecast CRAR with and without raises.'),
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
gm['A1'] = 'Poonawalla Fincorp - Q2FY27 management guidance mapped to model drivers'
gm['A1'].font = F('title')
heads = ['Parameter', 'Management guidance (Q2FY27 call, 09-Oct-2026, unless stated)', 'Model driver (cell)', 'FY27E',
         'FY28E', 'FY29E', 'How applied / comment']
for i, h in enumerate(heads):
    c = gm.cell(row=3, column=i + 1, value=h)
    c.font = F('x', True)
    c.fill = PatternFill("solid", fgColor="BDD7EE")
    c.alignment = Alignment(wrap_text=True, vertical='center')
for col, w in zip('ABCDEFG', [30, 48, 30, 12, 12, 12, 66]):
    gm.column_dimensions[col].width = w


def drv(code, key):
    s = REG[code]
    return f"{SHEETS[code]}!F{s.rows[key]}:H{s.rows[key]}"


def lk(code, key, col):
    return f"='{SHEETS[code]}'!{col}{REG[code].rows[key]}"


items = [
    ('AUM growth', '35-40% CAGR over the next couple of years (Q2FY27 run-rate +55% YoY)', ('DA', 'g_msme'),
     ('DA', 'aum_g'), PCT, 'Sum of product-group growth drivers: ~44% / ~36% / ~31%; FY27E above the band because H1 '
     'already delivered +22.6% on March.'),
    ('AUM (Rs Cr)', 'Aspiration: 5-6x AUM in five years from Mar-25 (Rs 35,631 Cr)', ('DA', 'g_pc'), ('DA', 'aum'), NUM0,
     'About 5.5x by FY30E.'),
    ('Gold-loan branches', 'About 400 additions in FY27 (400 at Mar-26; 550 at Sep-26)', ('DA', 'br_gold'),
     ('DA', 'br_gold'), NUM0, '800 at Mar-27; build slows thereafter.'),
    ('Gold-loan AUM (new products, Rs Cr)', 'New products 28% of Q2 disbursements; consumer-durable franchise to double in FY27',
     ('DA', 'g_gold'), ('DA', 'gold'), NUM0, 'Gold shown; education and consumer durable also grow well above the book.'),
    ('Portfolio yield', 'Yield 14.08%, disbursement yield ~200 bp higher; 25 bp lending-rate increase passed on',
     ('SP', 'calib'), ('SP', 'yld'), PCT, 'Product-mix yield x realisation factor; modelled on average net loans.'),
    ('Cost of borrowings', 'Q2 7.76%; rate-hike impact expected to be minimal', ('SP', 'r_oth'), ('SP', 'cof'), PCT,
     'FY28E carries about 20 bp of transmission.'),
    ('NIM incl. fees', 'Held above 9% for three quarters (Q2 9.26%)', ('PL', 'a_fee'), ('SP', 'nimf'), PCT,
     'Model basis is net total income on average net loans; close to, but not the same as, the company definition.'),
    ('Opex / AUM', 'Structural decline; 10-25 bp quarterly swings (Q2 4.15%)', ('PL', 'a_opex'), ('PL', 'opaum'), PCT,
     'Model uses a two-point average AUM, about 10 bp below the company basis.'),
    ('Cost to income', 'Operating leverage (Q2 44.8%)', ('PL', 'a_opex'), ('PL', 'cti'), PCT, 'Output.'),
    ('Credit cost / AUM', 'Structurally lower over one to two years (Q1 2.40%, Q2 2.19%)', ('PL', 'a_cc'), ('PL', 'cc'), PCT,
     'H1 on model basis ~2.2%; floor of 1.72% held for seasoning risk.'),
    ('GNPA', 'Slippage and write-offs to keep falling (Q2 1.20%)', ('AQ', 'gnpa_p'), ('AQ', 'gnpa_p'), PCT,
     'Held around 1.2%.'),
    ('Stage-3 coverage', 'Not guided (Q2 49.1%)', ('AQ', 'pcr'), ('AQ', 'pcr'), PCT, 'Held near 50%.'),
    ('Direct-assignment income', 'Not guided (Q2 nil; H1 Rs 51 Cr)', ('PL', 'a_derec'), ('PL', 'derec'), NUM,
     'Modest and rising.'),
    ('Insurance commission (Rs Cr)', 'Proposed regulation: management expects to absorb it', ('PL', 'a_inscut'),
     ('PL', 'fee_ins'), NUM, '40% haircut from FY28E; effective date and final rules not known.'),
    ('PAT (Rs Cr)', 'Not guided (H1FY27A Rs 683 Cr)', None, ('PL', 'pat'), NUM, 'Output.'),
    ('RoAA', 'Exit 3.0-3.5% by June 2028 (call of 17-Jul-2026, reiterated)', None, ('RT', 'v_roaa'), PCT,
     'Full-year averages; FY29E-30E are ~2.9%, so the model is deliberately a little below the target.'),
    ('RoAE', 'Not guided', None, ('RT', 'v_roae'), PCT, 'Diluted by the raises.'),
    ('Capital raise (Rs Cr)', 'Apr-26 QIP sufficient for 4-5 quarters; Rs 5,500 Cr approval, Rs 2,500 Cr used',
     ('BS', 'a_raise'), ('BS', 'a_raise'), NUM0, 'FY29E raise is a house assumption.'),
    ('CRAR', 'Comfortable headroom (18.68% at Sep-26)', ('CA', 'dens'), ('CA', 'crar'), PCT,
     'See Capital Adequacy for the no-raise path.'),
    ('Leverage (debt / equity)', 'Q2 4.30x', ('BS', 'a_lev'), ('CA', 'de'), XR, 'Output.'),
    ('Secured : unsecured mix', 'About half and half (Q2 52:48)', None, ('DA', 'm_lap'), PCT,
     'Output shown is the LAP share of AUM; the secured split is not modelled separately.'),
    ('Tax rate', 'Not guided (H1FY27A 25.2%)', ('PL', 'a_etr'), ('PL', 'etr'), PCT, 'Statutory 25.17%.'),
    ('Dividend per share (Rs)', 'Not guided (nil FY25A-26A to conserve capital)', ('PL', 'a_payout'), ('PL', 'dps'), NUM,
     'Nil FY27E-28E; token payout from FY29E.'),
    ('Other watch items', 'AI programme (143 projects, 84 live); cross-sell just starting; industry credit cycle benign',
     None, None, None, 'Qualitative only.'),
]
r = 4
for name, guide, d, o, fmt, how in items:
    gm.cell(r, 1, name).font = F('x', True)
    gm.cell(r, 2, guide).font = F('x')
    gm.cell(r, 3, drv(*d) if d else '-').font = F('note')
    if o:
        for col, mcol in ((4, 'F'), (5, 'G'), (6, 'H')):
            c = gm.cell(r, col, lk(o[0], o[1], mcol))
            c.number_format = fmt
            c.font = F('x')
    gm.cell(r, 7, how).font = F('x')
    for col in range(1, 8):
        gm.cell(r, col).alignment = Alignment(wrap_text=True, vertical='top', indent=1 if col == 7 else 0)
    r += 1
gm.cell(r + 1, 1, 'Units: Rs Crore unless stated. FY28E-FY29E items not guided by management are house assumptions. H1FY27 '
                  'actuals are on the Quarterly tab (columns J-L).').font = F('note')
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


# recalculate and save through a private Excel instance so cached values exist
try:
    import win32com.client
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        book = xl.Workbooks.Open(OUTFILE)
        try:
            xl.CalculateFull()
            book.Worksheets(1).Activate()
            book.Save()
        finally:
            book.Close(SaveChanges=False)
    finally:
        xl.Quit()
    print("recalculated in Excel")
except Exception as exc:
    print("Excel recalculation skipped:", exc)
