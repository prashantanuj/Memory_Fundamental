# -*- coding: utf-8 -*-
"""
Builds "Satin Creditcare - Financial Model.xlsx"

House pattern (framework of the Home First builder; NBFC-MFI peer CreditAccess Grameen):
Executive Summary, Ratios, Segment Profile, PL, BS, Disbursement-AUM, Quarterly,
Asset Quality, Capital Adequacy + the 'Q2FY27 Guidance Map' tab.

Satin Creditcare Network Ltd (NSE SATIN / BSE 539404) - NBFC-MFI, FV Rs 10.
STANDALONE is the modelling basis (credit-cost and RoA guidance are standalone);
consolidated AUM / PAT / net worth are carried as a memo block on 'Segment Profile'
because AUM growth is guided on a consolidated basis.
Filings report in Rs LAKH; every tab is Rs Crore (= lakh / 100) except 'Ratios' (Rs Mn).

FY23A-FY26A audited (FY22A memo in column K) + FY27E-FY30E forecast, rebased to
H1FY27 actuals and the Q2FY27 earnings call (29-Oct-2026).
Sources: SATIN_Financial_Data_Extract.md (this folder).

The script rebuilds the whole workbook on every run; a CMP typed into Ratios!B3 is
carried forward.  Rows are addressed by KEY (not row number): formula templates use
[key] / [key@p] (previous column) / [key@E] (fixed column) / [SHEET!key].
Do NOT re-run over a workbook the user has hand-edited.
"""
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
OUTFILE = os.path.join(HERE, "Satin Creditcare - Financial Model.xlsx")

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
BPS = '#,##0" bp";-#,##0" bp";"0 bp"'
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


def L(*v):
    """Rs lakh -> Rs crore."""
    out = [None if x is None else round(x / 100.0, 4) for x in v]
    return out[0] if len(out) == 1 else out


def P(*v):
    """percent number -> fraction."""
    out = [None if x is None else round(x / 100.0, 8) for x in v]
    return out[0] if len(out) == 1 else out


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

    def cells(self, key, label, mapping, fmt=NUM, bold=False):
        """Row with an explicit {column: value} mapping."""
        r = self.row(key, label, fmt=fmt, bold=bold)
        for c, v in mapping.items():
            self.pending.append((r, c, v, fmt, bold))
        return r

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
pl.note('Audited Ind-AS, restated from Rs lakh to Rs crore. Each year uses the latest presentation: FY26A and FY25A from '
        'AR2026 (FY25A re-presented there), FY24A from AR2025, FY23A from AR2024 (re-presented), FY22A memo (col K) from '
        'AR2023. FY23A/FY24A were not re-presented for the FY26 netting of about Rs 18 Cr between interest income and staff '
        'and other costs. Revenue and cost lines are hard-coded; subtotals are formulas and tie to reported PBT and PAT.')
pl.header(k='FY22A memo')

pl.section('1. Interest Income & Interest Cost')
pl.row('int_port', 'Interest income on portfolio loans', h=L(109402.91, 163234.79, 197724.75, 212298.05), k=L(110919.51),
       e='=[SP!m_int]')
pl.row('int_treas', 'Interest on deposits, CDs, CPs and T-bills', h=L(4632.95, 7847.16, 8443.53, 7886.89), k=L(5120.85),
       e='=[SP!treas_inc]')
pl.row('int_unw', 'Unwinding of interest on assigned portfolio', h=L(1972.58, 3794.27, 2700.65, 1252.87), k=L(970.38),
       e='=[a_unw]')
pl.row('int_tot', 'Total interest income', f='=[int_port]+[int_treas]+[int_unw]', kf='=[int_port]+[int_treas]+[int_unw]',
       bold=True)
pl.row('int_g', 'Interest income growth (%, YoY)', f=G('int_tot'), fmt=PCT)
pl.row('fc_int', 'Interest cost (borrowings, debentures, sub-debt, leases, bank charges)',
       h=L(56715.48, 81926.20, 92809.47, 96598.80), k=L(59903.42), e='=[SP!m_fc]')
pl.row('fc_g', 'Interest cost growth (%, YoY)', f=G('fc_int'), fmt=PCT)
pl.row('nii', 'NII (total interest income - interest cost)', f='=[int_tot]-[fc_int]', kf='=[int_tot]-[fc_int]',
       bold=True, shade=True)
pl.row('nii_g', 'NII growth (%, YoY)', f=G('nii'), fmt=PCT)

pl.section('2. Non-Interest Income, Derivative & Forex Effects')
pl.row('da', 'Net gain on derecognition (direct-assignment upfront gain)',
       h=L(20151.30, 25702.55, 22087.55, 33295.26), k=L(4954.65), e='=[a_da]*[DA!avg_off]')
pl.row('fv_inv', 'Fair-value gain on mutual funds and other investments', h=L(376.37, 1151.25, 2104.28, 3005.50),
       k=L(264.81), e='=[a_fv]')
pl.row('fv_sub', 'Fair-value gain / (loss) on investment in subsidiaries (non-cash)',
       h=L(35215.77, 387.46, 1291.42, -1823.19), k=0, e=[0, 0, 0, 0])
pl.row('fv_der', 'Derivative mark-to-market gain / (loss)', h=L(1038.89, -431.64, -309.76, 24914.74), k=L(1158.62),
       e=[0, 0, 0, 0])
pl.row('fee', 'Fees & commission income', h=L(2140.20, 2536.64, 1207.49, 998.09), k=L(2388.69),
       e='=[fee@p]*(1+[a_feeg])')
pl.row('oth', 'Rental, dividend, other operating and other income', h=L(410.44, 842.34, 658.10, 634.04), k=L(440.58),
       e='=[oth@p]*(1+[a_othg])')
pl.row('fx', 'Less: effect of exchange-rate changes (FY22A-24A: "other interest expense")',
       h=L(886.99, 1358.16, 2166.77, 21308.58), k=L(737.77), e=[0, 0, 0, 0])
pl.row('nonint', 'Non-interest income, net of forex effect', f='=[da]+[fv_inv]+[fv_sub]+[fv_der]+[fee]+[oth]-[fx]',
       kf='=[da]+[fv_inv]+[fv_sub]+[fv_der]+[fee]+[oth]-[fx]', bold=True)
pl.row('nonint_g', 'Non-interest income growth (%, YoY)', f=G('nonint'), fmt=PCT)
pl.row('totinc', 'Memo: total income as reported', f='=[int_tot]+[da]+[fv_inv]+[fv_sub]+[fv_der]+[fee]+[oth]',
       kf='=[int_tot]+[da]+[fv_inv]+[fv_sub]+[fv_der]+[fee]+[oth]')
pl.row('fc', 'Memo: total finance cost as reported', f='=[fc_int]+[fx]', kf='=[fc_int]+[fx]')

pl.r += 1
pl.row('nti', 'Net total income (company "NII" = total income - finance cost)', f='=[nii]+[nonint]',
       kf='=[nii]+[nonint]', bold=True, shade=True)
pl.row('nti_g', 'Net total income growth (%, YoY)', f=G('nti'), fmt=PCT)
pl.row('nim', 'NIM, company basis: net total income / average standalone AUM',
       f='=[nti]/AVERAGE([DA!aum@p],[DA!aum])', fmt=PCT, bold=True)

pl.section('3. Operating Expenses')
pl.row('emp', 'Employee benefits expense', h=L(31631.57, 36570.22, 49709.36, 58717.41), k=L(32442.01),
       e='=[opex]*[emp@E]/[opex@E]')
pl.row('dep', 'Depreciation & amortisation', h=L(1620.27, 1997.75, 2360.10, 2582.83), k=L(1378.79),
       e='=[opex]*[dep@E]/[opex@E]')
pl.row('oe', 'Other expenses', h=L(10970.62, 12179.51, 15244.94, 17684.84), k=L(8277.64), e='=[opex]-[emp]-[dep]')
pl.row('opex', 'Total operating expenditure', hf='=[emp]+[dep]+[oe]', kf='=[emp]+[dep]+[oe]',
       e='=[a_opex]*AVERAGE([DA!aum@p],[DA!aum])', bold=True)
pl.row('opex_g', 'Opex growth (%, YoY)', f=G('opex'), fmt=PCT)
pl.row('cti', 'Cost to income (opex / net total income)', f='=[opex]/[nti]', fmt=PCT)
pl.row('opx_aum', 'Opex / average AUM (company basis)', f='=[opex]/AVERAGE([DA!aum@p],[DA!aum])', fmt=PCT)

pl.r += 1
pl.row('ppop', 'Pre-Provision Operating Profit (PPOP)', f='=[nti]-[opex]', kf='=[nti]-[opex]', bold=True, shade=True)
pl.row('ppop_g', 'PPOP growth (%, YoY)', f=G('ppop'), fmt=PCT)
pl.row('imp', 'Impairment on financial instruments (credit cost)', h=L(39416.44, 14448.03, 50319.44, 46202.10),
       k=L(17542.43), e='=[a_cc]*AVERAGE([DA!aum@p],[DA!aum])')
pl.row('imp_g', 'Credit cost growth (%, YoY)', f=G('imp'), fmt=PCT)
pl.row('cc', 'Credit cost / average AUM (company and guidance basis)', f='=[imp]/AVERAGE([DA!aum@p],[DA!aum])', fmt=PCT,
       bold=True)
pl.row('cc_l', 'Credit cost / average gross on-book loans', f='=[imp]/AVERAGE([AQ!gross@p],[AQ!gross])', fmt=PCT)

pl.r += 1
pl.row('pbt', 'Profit Before Tax', f='=[ppop]-[imp]', kf='=[ppop]-[imp]', bold=True, shade=True)
pl.row('pbt_rep', 'Memo: PBT as reported', h=L(34100.04, 56584.95, 23297.93, 39367.69), k=L(5936.03))
pl.row('chk_pbt', 'CHECK: model PBT - reported (must be 0)', hf='=ROUND([pbt]-[pbt_rep],2)', kf='=ROUND([pbt]-[pbt_rep],2)')
pl.row('pbt_g', 'PBT growth (%, YoY)', f=G('pbt'), fmt=PCT)
pl.row('pbt_xs', 'Memo: PBT excluding fair-value gain / loss on subsidiaries', f='=[pbt]-[fv_sub]',
       kf='=[pbt]-[fv_sub]', bold=True)

pl.section('Tax')
pl.row('tax_c', 'Current tax (incl. earlier years)', h=L(-30.37, 6709.27, 7766.64, 1923.87), k=L(3132.23),
       e='=[a_etr]*[pbt]')
pl.row('tax_d', 'Deferred tax charge / (credit)', h=L(7697.49, 7591.27, -6124.94, 7235.75), k=L(-1218.71), e=[0, 0, 0, 0])
pl.row('tax', 'Total tax expense', f='=[tax_c]+[tax_d]', kf='=[tax_c]+[tax_d]', bold=True)
pl.row('etr', 'Effective tax rate (%)', f='=[tax]/[pbt]', fmt=PCT)

pl.r += 1
pl.row('pat', 'Profit After Tax (PAT)', f='=[pbt]-[tax]', kf='=[pbt]-[tax]', bold=True, shade=True)
pl.row('pat_rep', 'Memo: PAT as reported', h=L(26432.92, 42284.41, 21656.23, 30208.07), k=L(4022.51))
pl.row('chk_pat', 'CHECK: model PAT - reported (must be 0)', hf='=ROUND([pat]-[pat_rep],2)', kf='=ROUND([pat]-[pat_rep],2)')
pl.row('pat_g', 'PAT growth (%, YoY)', f=G('pat'), fmt=PCT)
pl.row('oci', 'Other comprehensive income (net of tax)', h=L(-1904.81, -6.45, -4107.36, -1665.84), k=L(-2921.73),
       e=[0, 0, 0, 0])
pl.row('tci', 'Total comprehensive income', f='=[pat]+[oci]', bold=True)

pl.section('Per-Share Data (FV Rs 10; no dividend declared FY22A-26A, none modelled)')
pl.row('shares', 'Period-end shares outstanding (Cr)', f='=[BS!shares]', kf='=[BS!shares]', fmt='0.0000')
pl.row('eps', 'EPS (Rs) - reported basic (A) / PAT / period-end shares (E)', hf='=[eps_rep]', kf='=[eps_rep]',
       e='=[pat]/[shares]', bold=True, shade=True)
pl.row('eps_dil', 'EPS (Rs) - fully diluted for unconverted promoter warrants', hf='=[eps_rep]',
       e='=[pat]/([shares]+[BS!warr])')
pl.row('eps_rep', 'EPS as reported - basic (Rs)', h=[33.79, 43.01, 19.69, 27.46], k=5.76)
pl.row('eps_g', 'EPS growth (%, YoY)', f=G('eps'), fmt=PCT)
pl.row('dps', 'Dividend per share (Rs)', h=[0, 0, 0, 0], k=0, e=[0, 0, 0, 0])

pl.section('Assumptions - P&L Drivers (FY27E-30E)', years=True)
pl.row('a_unw', 'Unwinding income on assigned portfolio (Rs Cr)', h=['=[int_unw]'] * 4, e=[15.0, 15.0, 15.0, 15.0])
pl.row('a_da', 'Direct-assignment gain, % of average off-book AUM', hf='=[da]/[DA!avg_off]',
       e=P(12.6, 11.8, 11.4, 11.0), fmt=PCT)
pl.row('a_fv', 'Investment fair-value gain, net of any hedge / forex result (Rs Cr)', h=['=[fv_inv]'] * 4,
       e=[65.0, 55.0, 60.0, 65.0])
pl.row('a_feeg', 'Fees & commission growth (%)', hf=G('fee'), e=P(8, 15, 15, 15), fmt=PCT)
pl.row('a_othg', 'Other income growth (%)', hf=G('oth'), e=P(10, 12, 12, 12), fmt=PCT)
pl.row('a_opex', 'Opex, % of average AUM', hf='=[opx_aum]', e=P(6.40, 6.10, 5.90, 5.80), fmt=PCT)
pl.row('a_cc', 'Credit cost, % of average AUM', hf='=[cc]', e=P(2.80, 3.00, 3.10, 3.20), fmt=PCT)
pl.row('a_etr', 'Effective tax rate (%)', hf='=[etr]', e=P(25.17, 25.17, 25.17, 25.17), fmt=PCT)
pl.note('Basis (Q2FY27 call, 29-Oct-2026, and H1FY27 actuals - PAT Rs 292 Cr, +209% YoY): FY27 standalone credit cost guided '
        '3.0-3.5% (H1 2.77% including a Rs 50 Cr overlay; 2.0% without it) - modelled 2.8%, which leaves room to take the '
        'overlay towards the Rs 100 Cr internal target; FY28E-30E step up towards the 3.3% cross-cycle average management '
        'cites. NIM output is set by the yield and funding inputs on Segment Profile (management: ~14.5% sustainable). Opex '
        'ratio eases from 6.5% (FY26A) as the 392 branches opened in FY26 mature. Forex borrowings are fully hedged: the '
        'forecast shows no separate derivative or forex line. Tax at the 25.17% statutory rate (H1FY27 24.4%).')

###############################################################################
# BS
###############################################################################
bs = Sheet('BS', 'BALANCE SHEET - STANDALONE (Rs Cr)')
bs.note('Audited Ind-AS, Rs lakh restated to Rs crore, same restatement basis as the PL tab (FY25A from AR2026, FY24A from '
        'AR2025, FY23A from AR2024, FY22A memo from AR2023). Investments include the wholly owned subsidiaries, carried at '
        'fair value through P&L. FY27E-30E: "Cash & bank balances" is the balancing item, CHECK row = 0.00.')
bs.header(k='FY22A memo')
bs.section('Liabilities & Equity')
bs.row('esc', 'Equity share capital (FV Rs 10)', h=L(8479.63, 11004.32, 11004.32, 11004.32), k=L(7459.12),
       e='=[shares]*10+0.0551')
bs.row('oth_eq', 'Other equity (incl. money against warrants)', h=L(182892.05, 255729.95, 273323.48, 301878.50),
       k=L(153165.71), e='=[oth_eq@p]+[PL!pat]+[PL!oci]+[a_cap]-([esc]-[esc@p])')
bs.row('nw', 'Net worth', f='=[esc]+[oth_eq]', kf='=[esc]+[oth_eq]', bold=True, shade=True)
bs.row('debt', 'Debt securities (NCDs incl. foreign-currency)', h=L(109144.08, 101416.58, 166322.82, 131477.31),
       k=L(118743.75), e='=[a_ncd]*[borr_tot]')
bs.row('borr', 'Borrowings other than debt securities (term loans, ECB, securitisation, CP, leases)',
       h=L(400477.70, 585312.08, 580812.20, 800642.76), k=L(382504.26), e='=[borr_tot]-[debt]-[sub]')
bs.row('sub', 'Subordinated liabilities', h=L(35126.25, 32767.40, 32817.75, 21099.23), k=L(45034.73), e='=[a_sub]')
bs.row('borr_tot', 'Total borrowings', hf='=[debt]+[borr]+[sub]', kf='=[debt]+[borr]+[sub]', e='=[a_lev]*[loans]', bold=True)
bs.row('oth_l', 'Other liabilities & provisions (payables, other financial, tax, provisions)',
       h=L(28419.94, 21870.58, 24363.01, 53525.79), k=L(30632.93), e='=[a_othl]*[loans]')
bs.row('tl', 'Total Liabilities & Equity', f='=[nw]+[borr_tot]+[oth_l]', kf='=[nw]+[borr_tot]+[oth_l]', bold=True, shade=True)

bs.section('Assets')
bs.row('loans', 'Loans (net of ECL allowance)', h=L(568421.19, 795143.90, 858753.89, 949233.03), k=L(489739.76), e='=[DA!net]')
bs.row('inv', 'Investments (subsidiaries and treasury)', h=L(74151.81, 82481.45, 91365.13, 118677.66), k=L(33616.86),
       e='=[inv@p]+[a_subinf]')
bs.row('inv_sub', '  of which: wholly owned subsidiaries (memo, FY25A-26A)', h=[None, None, L(85854.79), L(104126.58)])
bs.row('deriv', 'Derivative financial instruments (hedges on foreign borrowings)', h=L(2231.64, 1800.00, 1490.24, 27039.52),
       k=L(1192.75), e='=[a_der]')
bs.row('fa', 'Fixed assets (PPE, investment property, CWIP, intangibles)', h=L(9137.91, 9314.17, 9447.53, 10621.18),
       k=L(8830.20), e='=[fa@p]*(1+[a_fag])')
bs.row('oth_a', 'Other assets (receivables, other financial, tax, other)', h=L(7721.66, 5707.23, 5926.83, 9799.92),
       k=L(12694.97), e='=[a_otha]*[loans]')
bs.row('cash', 'Cash, cash equivalents & bank balances (balancing item)', h=L(102875.44, 113654.16, 121659.96, 204256.60),
       k=L(191465.96), e='=[tl]-[loans]-[inv]-[deriv]-[fa]-[oth_a]')
bs.row('ta', 'Total Assets', f='=[loans]+[inv]+[deriv]+[fa]+[oth_a]+[cash]', kf='=[loans]+[inv]+[deriv]+[fa]+[oth_a]+[cash]',
       bold=True, shade=True)
bs.r += 1
bs.row('ta_rep', 'Memo: reported Total Assets', h=L(764539.65, 1008100.91, 1088643.58, 1319627.91), k=L(737540.50))
bs.row('chk', 'CHECK: Total Assets - Total Liabilities & Equity (must = 0)', f='=ROUND([ta]-[tl],4)', kf='=ROUND([ta]-[tl],4)')
bs.row('chk_rep', 'CHECK: model Total Assets - reported (historical, rounding only)', hf='=ROUND([ta]-[ta_rep],2)',
       kf='=ROUND([ta]-[ta_rep],2)')
bs.row('cash_ta', 'Cash & bank / total assets (liquidity check)', f='=[cash]/[ta]', fmt=PCT)
bs.row('iea', 'Interest-earning assets = net loans + investments (NIM base, CreditAccess model definition)',
       f='=[loans]+[inv]', kf='=[loans]+[inv]')

bs.section('Per-Share Inputs')
bs.row('shares', 'Period-end shares outstanding (Cr, excl. welfare-trust shares)', hf='=([esc]-0.0551)/10',
       kf='=([esc]-0.0551)/10', e='=[shares@p]+[a_shr]', fmt='0.0000')
bs.row('warr', 'Promoter warrants outstanding (Cr shares)', e=[0.385, 0, 0, 0], fmt='0.0000')
bs.row('warr_due', 'Warrant money still to be received (Rs Cr)', e=[75.07, 0, 0, 0])
bs.row('warr_paid', 'Warrant money received but shares not yet issued (Rs Cr)', e=[25.03, 0, 0, 0])
bs.row('bvps', 'Book value per share (Rs) - fully diluted for unconverted warrants',
       f='=([nw]+[warr_due])/([shares]+[warr])', kf='=([nw]+[warr_due])/([shares]+[warr])', bold=True)

bs.section('Assumptions - Balance Sheet Drivers (FY27E-30E)', years=True)
bs.row('a_lev', 'Total borrowings / net loans (x)', hf='=[borr_tot]/[loans]', e=[0.950, 0.930, 0.920, 0.910], fmt=XR)
bs.row('a_ncd', 'Debt securities, % of total borrowings', hf='=[debt]/[borr_tot]', e=P(13.5, 13.0, 13.0, 13.0), fmt=PCT)
bs.row('a_sub', 'Subordinated liabilities (Rs Cr)', h=['=[sub]'] * 4, e=[480.0, 500.0, 500.0, 480.0])
bs.row('a_othl', 'Other liabilities & provisions, % of net loans', hf='=[oth_l]/[loans]', e=P(5.5, 5.0, 4.8, 4.6), fmt=PCT)
bs.row('a_subinf', 'Equity infused into subsidiaries (Rs Cr)', e=[250.0, 250.0, 250.0, 200.0])
bs.row('a_der', 'Derivative assets (Rs Cr)', h=['=[deriv]'] * 4, e=[225.0, 225.0, 225.0, 225.0])
bs.row('a_fag', 'Fixed assets growth (%)', hf=G('fa'), e=P(8, 10, 10, 10), fmt=PCT)
bs.row('a_otha', 'Other assets, % of net loans', hf='=[oth_a]/[loans]', e=P(1.10, 1.10, 1.10, 1.10), fmt=PCT)
bs.row('a_shr', 'New shares (Cr): ESOP FY27E; promoter warrant conversion FY28E', e=[0.0070, 0.3850, 0, 0], fmt='0.0000')
bs.row('a_cap', 'Cash received from warrants (Rs Cr)', e=[25.03, 75.07, 0, 0])
bs.note('Borrowings / net loans: FY25A 0.91x, FY26A 1.00x, Sep-26 0.98x; eased to 0.91x by FY30E as retained earnings fund '
        'growth. 38.5 lakh fully convertible warrants at Rs 260 were allotted to the promoter company on 3-Aug-2026 (25%, '
        'Rs 25 Cr, received); the balance Rs 75 Cr and the shares are assumed in FY28E (statutory window 18 months). '
        'Subsidiary infusion: Rs 182 Cr done in H1FY27 (Q1 Rs 60 Cr, Q2 Rs 122 Cr; cash-flow statement); Rs 250 Cr assumed for '
        'FY27 as a house estimate. Subsidiary fair-value changes are not forecast. No other equity raise. '
        'The company holds a large liquidity buffer (cash and bank 15% of assets at Mar-26 and Sep-26).')

###############################################################################
# Disbursement-AUM
###############################################################################
da = Sheet('DA', 'AUM BUILD, DISBURSEMENTS & FRANCHISE METRICS (Rs Cr)')
da.note('Standalone AUM = own book plus assigned (direct-assignment) portfolio managed by the company. "On-book gross loans" '
        'here is the Ind-AS gross carrying amount, so "off-book" is the derived difference; the company-reported on-book / '
        'off-book principal (shown as memo) differs by 2-3% for EIR and related adjustments. FY27E-30E: AUM growth is the '
        'primary driver.')
da.header(k='FY22A memo')
da.section('1. Standalone AUM Build')
da.row('aum_g', 'Standalone AUM growth (%, YoY)', hf='=[aum]/[aum@p]-1', e=P(19.0, 17.0, 16.0, 15.0), fmt=PCT)
da.row('aum', 'Standalone AUM (Rs Cr)', h=[7929, 10593, 11316, 12853], k=6409, e='=[aum@p]*(1+[aum_g])', bold=True, shade=True)
da.row('avg_aum', 'Average standalone AUM', f='=AVERAGE([aum@p],[aum])')
da.row('off_pct', 'Off-book share of AUM (%)', hf='=[off]/[aum]', kf='=[off]/[aum]', e=P(23.5, 23.0, 22.5, 22.5), fmt=PCT)
da.row('off', 'Off-book AUM (AUM - on-book gross loans)', hf='=[aum]-[gross]', kf='=[aum]-[gross]', e='=[aum]*[off_pct]')
da.row('avg_off', 'Average off-book AUM', f='=AVERAGE([off@p],[off])')
da.row('gross', 'On-book gross loans (Ind-AS)', hf='=[AQ!gross]', kf='=[AQ!gross]', e='=[aum]-[off]', bold=True)
da.row('ecl_pct', 'ECL allowance on loans, % of gross', f='=[AQ!ecl_cov]', kf='=[AQ!ecl_cov]', fmt=PCT)
da.row('net', 'On-book net loans (feeds BS)', hf='=[BS!loans]', kf='=[BS!loans]', e='=[gross]*(1-[ecl_pct])', bold=True, shade=True)
da.row('net_g', 'Net loan growth (%, YoY)', f='=[net]/[net@p]-1', fmt=PCT)
da.row('onb_co', 'Memo: company-reported on-book portfolio', h=[None, None, 8722, 9539])
da.row('off_co', 'Memo: company-reported off-book portfolio', h=[None, None, 2594, 3314])

da.section('2. Disbursements & Run-off (standalone)', years=True, k='FY22A memo')
da.row('disb', 'Disbursements (Rs Cr)', h=[7390, 9691, 9837, 11202], k=4031, e='=[disb@p]*(1+[disb_g])', bold=True)
da.row('disb_g', 'Disbursement growth (%, YoY)', hf='=[disb]/[disb@p]-1', e=P(24.0, 17.0, 16.0, 15.0), fmt=PCT)
da.row('disb_aum', 'Disbursements / opening AUM (%)', f='=[disb]/[aum@p]', fmt=PCT)
da.row('runoff', 'Implied run-off (repayment, prepayment, write-off), % of opening AUM', f='=([aum@p]+[disb]-[aum])/[aum@p]',
       fmt=PCT)

da.section('3. Franchise & Productivity (standalone)', years=True, k='FY22A memo')
da.row('br', 'Branches (nos.)', h=[1078, 1236, 1454, 1841], k=1029, e='=[br@p]+[br_add]', fmt=NUM0)
da.row('br_add', 'Branch additions (nos.)', hf='=[br]-[br@p]', e=[90, 125, 125, 125], fmt=NUM0)
da.row('emp', 'Employees (nos.)', h=[9222, 11363, 15189, 16212], e=[17000, 18000, 19000, 20000], fmt=NUM0)
da.row('lo', 'Loan officers (nos., as disclosed)', h=[7449, 9309, 11509, 11867], fmt=NUM0)
da.row('cli', 'Active clients (lakh)', h=[25.59, 33.39, 32.87, 32.82], k=24.54, e=[34.0, 35.5, 37.0, 38.5])
da.row('aum_br', 'AUM per branch (Rs Cr)', f='=[aum]/[br]')
da.row('disb_br', 'Disbursements per branch (Rs Cr)', f='=[disb]/[br]')
da.cells('aum_emp', 'AUM per employee (Rs Cr)', {c: '=[aum]/[emp]' for c in A})
da.row('aum_cli', 'AUM per client (Rs)', f='=[aum]*100/[cli]', fmt=NUM0)

da.section('4. Consolidated AUM (guidance basis)', years=True, k='FY22A memo')
da.row('shfl', 'Satin Housing Finance (SHFL) AUM', h=[505, 756, 920, 1267], e='=[shfl@p]*(1+[shfl_g])')
da.row('sfl', 'Satin Finserv (SFL) AUM - MSME (FY23A derived)', h=[681, 501, 548, 1054], e='=[sfl@p]*(1+[sfl_g])')
da.row('shfl_g', 'SHFL AUM growth (%)', hf='=IFERROR([shfl]/[shfl@p]-1,"n/m")', e=P(8, 18, 20, 20), fmt=PCT)
da.row('sfl_g', 'SFL AUM growth (%)', hf='=IFERROR([sfl]/[sfl@p]-1,"n/m")', e=P(118, 55, 40, 32), fmt=PCT)
da.row('caum', 'Consolidated AUM (Rs Cr)', hf='=[aum]+[shfl]+[sfl]', e='=[aum]+[shfl]+[sfl]', k=7617, bold=True, shade=True)
da.row('caum_g', 'Consolidated AUM growth (%, YoY)', f='=[caum]/[caum@p]-1', fmt=PCT, bold=True)
da.row('scnl_msme', 'MSME loans inside the standalone AUM (FY25A derived)', h=[None, None, 321, 357], e=[420, 550, 700, 850])
da.cells('nonmfi', 'Non-microfinance AUM (SHFL + SFL + standalone MSME)', {c: '=[shfl]+[sfl]+[scnl_msme]' for c in 'DEFGHI'})
da.cells('nonmfi_p', 'Non-microfinance share of consolidated AUM (%)', {c: '=[nonmfi]/[caum]' for c in 'DEFGHI'}, fmt=PCT)
da.row('cdisb', 'Consolidated disbursements (actuals)', h=[8087, 10549, 10663, 12514], k=4856)
da.note('Guidance: consolidated AUM +20-25% in FY27 (upper end indicated on the Q2FY27 call; about Rs 18,200-18,900 Cr) and '
        'Rs 32,000 Cr by FY2030 with about 30% from outside microfinance. Sep-26: standalone Rs 13,608 Cr (+23% YoY), SHFL '
        'Rs 1,219 Cr (+19%), SFL Rs 1,761 Cr (+184%), consolidated Rs 16,589 Cr (+31%). Branches: about 50 more in H2FY27 and '
        '100-150 in FY28.')

###############################################################################
# Segment Profile
###############################################################################
sp = Sheet('SP', 'PORTFOLIO, YIELD, FUNDING & GROUP PROFILE (Rs Cr)')
sp.note('Standalone Satin is a single lending segment (microfinance, plus a small MSME book). This tab carries the portfolio '
        'mix, the live yield and cost-of-funds builds (they drive PL interest lines), the company operating ratios, funding '
        'and state mix, and the consolidated memo.')
sp.header(k='FY22A memo')
sp.section('1. Standalone Gross Loan Mix (before processing-fee adjustment)')
sp.row('mix_mfi', 'Microfinance loans (gross)', h=[None, None, L(875309.68), L(950084.91)])
sp.row('mix_msme', 'MSME loans (gross)', h=[None, None, L(21437.65), L(35881.02)])
sp.cells('mix_msme_p', 'MSME share of the standalone on-book gross loans', {c: '=[mix_msme]/([mix_msme]+[mix_mfi])' for c in 'DE'}, fmt=PCT)

sp.section('2. Yield Build - LIVE DRIVER for interest income (FY27E-30E)', years=True, k='FY22A memo')
sp.row('avg_loans', 'Average net loans', f='=AVERAGE([BS!loans@p],[BS!loans])')
sp.row('yld', 'Yield on average net loans (%) - implied (A) / input (E)', hf='=[PL!int_port]/[avg_loans]',
       e=P(25.00, 24.90, 24.70, 24.45), fmt=PCT, bold=True)
sp.row('m_int', 'Model interest on portfolio loans (Rs Cr)', f='=[yld]*[avg_loans]', bold=True)
sp.row('treas_base', 'Treasury base: opening cash & bank balances', f='=[BS!cash@p]')
sp.row('treas_y', 'Yield on treasury base (%)', hf='=[PL!int_treas]/[treas_base]', e=P(4.50, 4.50, 4.40, 4.40), fmt=PCT)
sp.row('treas_inc', 'Treasury interest income (Rs Cr)', f='=[treas_y]*[treas_base]', hf='=[PL!int_treas]')
sp.row('chk_int', 'Check: model portfolio interest - PL (must = 0)', f='=ROUND([m_int]-[PL!int_port],1)')
sp.note('FY23A-26A implied yield 20.7% / 23.9% / 23.9% / 23.5% (risk-based pricing from FY23). Forecast uses two-point average '
        'loans, which sits above the full-year average in a growing book: H1FY27 total interest income annualises to ~26% of '
        'average net loans. FY27E 25.0% reflects that run-rate; a gentle glide to 24.45% allows for competition and a '
        'rising-rate pass-through that protects NIM rather than expands it. Treasury income is struck on OPENING cash so the '
        'balance-sheet plug creates no circular reference.')

sp.section('3. Cost of Funds Build - LIVE DRIVER for interest cost (FY27E-30E)', years=True, k='FY22A memo')
sp.row('b_ncd', 'Debt securities - period end', f='=[BS!debt]', kf='=[BS!debt]')
sp.row('b_oth', 'Other borrowings - period end', f='=[BS!borr]', kf='=[BS!borr]')
sp.row('b_sub', 'Subordinated liabilities - period end', f='=[BS!sub]', kf='=[BS!sub]')
sp.row('b_tot', 'Total borrowings', f='=[b_ncd]+[b_oth]+[b_sub]', kf='=[b_ncd]+[b_oth]+[b_sub]', bold=True)
sp.row('r_ncd', 'Cost of debt securities (%)', hf='=[i_ncd]/AVERAGE([b_ncd@p],[b_ncd])', e=P(11.50, 11.55, 11.50, 11.45), fmt=PCT)
sp.row('r_oth', 'Cost of other borrowings (%, incl. leases, bank charges)', hf='=[i_oth]/AVERAGE([b_oth@p],[b_oth])',
       e=P(11.15, 11.25, 11.20, 11.15), fmt=PCT)
sp.row('r_sub', 'Cost of subordinated liabilities (%)', hf='=[i_sub]/AVERAGE([b_sub@p],[b_sub])',
       e=P(12.50, 12.40, 12.30, 12.20), fmt=PCT)
sp.row('i_ncd', 'Interest on debt securities (Rs Cr)', h=L(12625.36, 13272.43, 20340.25, 17034.61), k=L(18443.01),
       e='=[r_ncd]*AVERAGE([b_ncd@p],[b_ncd])')
sp.row('i_oth', 'Interest on other borrowings, leases and charges (Rs Cr)', hf='=[PL!fc_int]-[i_ncd]-[i_sub]',
       e='=[r_oth]*AVERAGE([b_oth@p],[b_oth])')
sp.row('i_sub', 'Interest on subordinated liabilities (Rs Cr)', h=L(5571.18, 4334.37, 5297.75, 2486.50), k=L(6637.98),
       e='=[r_sub]*AVERAGE([b_sub@p],[b_sub])')
sp.row('m_fc', 'Model interest cost (Rs Cr)', f='=[i_ncd]+[i_oth]+[i_sub]', bold=True)
sp.row('cof', 'Blended cost of borrowings (%, interest cost / average borrowings)',
       f='=[m_fc]/AVERAGE([b_tot@p],[b_tot])', fmt=PCT, bold=True)
sp.row('spread_m', 'Model spread: loan yield - cost of borrowings (%)', f='=[yld]-[cof]', fmt=PCT, bold=True, shade=True)
sp.note('Year-end-point averages make the historical instrument rates noisy (large intra-year repayments in FY25A). H1FY27 '
        'blended cost on this basis ~11.3%. Marginal borrowing cost: 10.82% (Q4FY26), 10.52% (Q1FY27), 10.28% (Q2FY27). About '
        '50% of borrowings are floating, repricing half-yearly or annually; FY28E carries +10 bp.')

sp.section('4. Company-Reported Standalone Ratios (reference; company definitions on average AUM)', years=True)
for key, lab, v25, v26 in [('co_yld', 'Gross yield (adjusted for MTM and forex)', 21.54, 23.37),
                           ('co_cof', 'Financial cost ratio', 8.67, 9.76),
                           ('co_nim', 'NIM', 12.87, 13.62), ('co_opex', 'Operating expense ratio', 6.15, 6.54),
                           ('co_cc', 'Loan loss ratio', 4.59, 3.82), ('co_roa', 'Return on assets', 2.07, 2.51),
                           ('co_roe', 'Return on equity', 7.86, 10.12), ('co_cti', 'Cost to income', 47.77, 47.99)]:
    sp.row(key, lab, h=[None, None, P(v25), P(v26)], fmt=PCT)
sp.note('FY25A/FY26A as first presented with the Q4FY26 results; the FY26 figures were later regrouped. Model NIM, opex ratio, '
        'loan loss ratio, RoA and RoE reproduce the FY26A company figures (PL and Ratios tabs).')

sp.section('5. Standalone Funding Mix (% of debt incl. assignment) and Lender Mix')
sp.header(['Mar-26', 'Sep-26'], ['B', 'C'])
for key, lab, v in [('fm_tl', 'Term loans and PTC', (52.0, 53)), ('fm_da', 'Direct assignment', (22.6, 23)),
                    ('fm_ncd', 'NCD', (10.3, 14)), ('fm_ecb', 'ECB', (14.9, 11)), ('fm_cp', 'Commercial paper', (0.2, 0.2)),
                    ('ln_bank', 'Lender: banks', (70.1, 73)), ('ln_for', 'Lender: overseas funds', (13.7, 12)),
                    ('ln_nbfc', 'Lender: NBFCs', (4.8, 6)), ('ln_dfi', 'Lender: domestic financial institutions', (11.4, 10))]:
    sp.cells(key, lab, {'B': P(v[0]), 'C': P(v[1])}, fmt=PCT)
sp.note('75 active lenders at Mar-26 and 69 at Sep-26 (top ten ~55%). Foreign sources ~20% of debt, fully hedged. ICRA long-term '
        'rating A (Stable). Average maturity of assets 18.0 months against 26.8 months for liabilities (Sep-26).')

sp.section('6. State Mix - Standalone On-book Portfolio')
sp.header(['Mar-26 Rs Cr', 'Mar-26 share', 'Mar-26 PAR90', 'Sep-26 Rs Cr', 'Sep-26 share', 'Sep-26 PAR90'], QC)
for i, (lab, a, b, c, d, e_, f_) in enumerate([
        ('Uttar Pradesh', 2204, 23.1, 3.0, 2289, 23, 1.8), ('Assam', 1307, 13.7, 0.7, 1585, 16, 0.4),
        ('Bihar', 1314, 13.8, 3.9, 1265, 12, 2.1), ('West Bengal', 1016, 10.6, 3.8, 1071, 11, 2.7),
        ('Madhya Pradesh', 600, 6.3, 4.0, 621, 6, 3.4), ('Punjab', 393, 4.1, 1.5, 443, 4, 0.9),
        ('Others', 2705, 28.4, 3.7, 2883, 28, 2.4)]):
    r = sp.row(f'st{i}', lab)
    for col, v, fm in zip(QC, [a, P(b), P(c), d, P(e_), P(f_)], [NUM0, PCT, PCT, NUM0, PCT, PCT]):
        sp.pending.append((r, col, v, fm, False))
sp.note('Karnataka and Maharashtra, flagged by the market for drought risk, are about 1% each of the on-book portfolio.')

sp.section('7. Consolidated Memo (P&L, balance sheet and per share)', years=True)
sp.row('c_ti', 'Consolidated total income', h=L(155089.26, 224052.78, 257860.14, 316087.41))
sp.row('c_fc', 'Consolidated finance cost (incl. forex effect)', h=L(61673.10, 90102.14, 104860.75, 131140.42))
sp.row('c_opex', 'Consolidated operating expenses', h=L(52896.94, 60582.31, 77378.76, 92246.97))
sp.row('c_imp', 'Consolidated impairment', h=L(39995.15, 15079.54, 52043.84, 49494.62))
sp.row('c_pbt', 'Consolidated PBT', hf='=[c_ti]-[c_fc]-[c_opex]-[c_imp]')
sp.row('c_pat_rep', 'Consolidated PAT as reported', h=L(481.31, 43593.80, 18612.60, 33220.98))
sp.cells('sub_aum', 'Average subsidiary AUM (SHFL + SFL)',
         {c: '=AVERAGE([DA!shfl@p]+[DA!sfl@p],[DA!shfl]+[DA!sfl])' for c in 'CDEFGHI'})
sp.row('sub_roa', 'Net contribution of subsidiaries, % of their average AUM', e=P(0.80, 1.40, 1.75, 1.90), fmt=PCT)
sp.row('sub_pat', 'Subsidiaries and consolidation effect on PAT', hf='=[c_pat_rep]-[PL!pat]', e='=[sub_roa]*[sub_aum]')
sp.row('c_pat', 'Consolidated PAT', hf='=[c_pat_rep]', e='=[PL!pat]+[sub_pat]', bold=True, shade=True)
sp.row('c_pat_g', 'Consolidated PAT growth (%)', f=G('c_pat'), fmt=PCT)
sp.row('c_nw', 'Consolidated total equity (incl. non-controlling interest)',
       h=L(162812.44, 240084.83, 254286.31, 286751.79), e='=[c_nw@p]+[c_pat]+[BS!a_cap]', bold=True)
sp.row('c_ta', 'Consolidated total assets (actuals)', h=L(784956.81, 1048470.51, 1159180.97, 1438676.73))
sp.row('c_loans', 'Consolidated loans (actuals)', h=L(632885.67, 890812.44, 986988.88, 1139764.05))
sp.row('c_borr', 'Consolidated borrowings (actuals)', h=L(591124.74, 790963.62, 879143.76, 1099145.87))
sp.row('c_eps', 'Consolidated EPS (Rs)', h=[0.62, 44.34, 16.92, 30.20], e='=[c_pat]/[BS!shares]', bold=True)
sp.row('c_bvps', 'Consolidated book value per share (Rs), fully diluted for unconverted warrants',
       f='=([c_nw]+[BS!warr_due])/([BS!shares]+[BS!warr])', bold=True)
sp.cells('c_roe', 'Consolidated return on average equity (%)',
         dict({'B': 'n.c.'}, **{c: '=[c_pat]/AVERAGE([c_nw@p],[c_nw])' for c in 'CDEFGHI'}), fmt=PCT)
sp.note('FY23A standalone PAT (Rs 264 Cr) contains a Rs 352 Cr fair-value gain on the subsidiaries that is eliminated on '
        'consolidation (consolidated PAT Rs 5 Cr). Forecast consolidated PAT = standalone PAT + subsidiary contribution '
        '(H1FY27: consolidated Rs 299 Cr against standalone Rs 292 Cr, with subsidiaries still absorbing build-out cost). '
        'Consolidated equity carries subsidiaries at book and is below standalone net worth, so use it for conservative '
        'price-to-book. FY23A consolidated RoE is not computed (n.c.; no FY22A consolidated equity in the model).')

###############################################################################
# Asset Quality
###############################################################################
aq = Sheet('AQ', 'ASSET QUALITY & PROVISIONING - STANDALONE (Rs Cr)')
aq.note('Ind-AS stage tables from the annual reports (gross carrying amount and loss allowance). Stage 3 = more than 90 days '
        'past due. The company also quotes PAR 90 on on-book principal (memo), which runs slightly below the Ind-AS ratio. '
        'FY27E-30E: GNPA %, Stage-3 coverage and total ECL cover are inputs.')
aq.header(k='FY22A memo')
aq.section('1. GNPA / NNPA / Coverage')
aq.row('gross', 'Gross on-book loans', hf='=[s1g]+[s2g]+[s3g]', kf='=[s1g]+[s2g]+[s3g]', e='=[DA!gross]')
aq.row('gnpa_p', 'Gross Stage 3 (%, of gross loans)', hf='=[gnpa]/[gross]', kf='=[gnpa]/[gross]',
       e=P(2.20, 2.60, 2.80, 2.90), fmt=PCT, bold=True, shade=True)
aq.row('gnpa', 'Gross Stage 3 (Rs Cr)', hf='=[s3g]', kf='=[s3g]', e='=[gnpa_p]*[gross]')
aq.row('pcr', 'Stage-3 coverage (Stage-3 ECL / gross Stage 3)', hf='=[ecl3]/[gnpa]', kf='=[ecl3]/[gnpa]',
       e=P(80, 75, 72, 70), fmt=PCT)
aq.row('ecl3', 'Stage-3 ECL (Rs Cr)', hf='=[s3p]', kf='=[s3p]', e='=[pcr]*[gnpa]')
aq.row('nnpa', 'Net Stage 3 (Rs Cr)', f='=[gnpa]-[ecl3]', kf='=[gnpa]-[ecl3]')
aq.row('nnpa_p', 'NNPA (%, net Stage 3 / net loans)', f='=[nnpa]/[BS!loans]', kf='=[nnpa]/[BS!loans]', fmt=PCT, bold=True)
aq.row('ecl_cov', 'Total ECL on loans / gross loans (%)', hf='=[ecl_tot]/[gross]', kf='=[ecl_tot]/[gross]',
       e=P(2.60, 2.60, 2.55, 2.50), fmt=PCT)
aq.row('ecl_tot', 'Total ECL allowance on loans (Rs Cr)', hf='=[s1p]+[s2p]+[s3p]', kf='=[s1p]+[s2p]+[s3p]',
       e='=[ecl_cov]*[gross]')
aq.row('opcr', 'Total ECL / gross Stage 3 (overall coverage)', f='=[ecl_tot]/[gnpa]', kf='=[ecl_tot]/[gnpa]', fmt=PCT)
aq.row('nnpa_nw', 'Net Stage 3 / net worth (%)', f='=[nnpa]/[BS!nw]', fmt=PCT)

aq.section('2. Credit Cost & Write-offs', years=True, k='FY22A memo')
aq.row('cc_amt', 'Impairment charge (P&L)', f='=[PL!imp]', kf='=[PL!imp]')
aq.row('wo_pl', 'of which: loans written off, net of recoveries (P&L note)', h=L(58656.84, 9518.15, 26444.18, 32421.95),
       k=L(11810.92))
aq.row('wo_g', 'Gross write-offs (stage movement, A) / implied = charge - change in ECL (E)',
       h=L(63230.32, 13203.26, 30113.91, 35217.73), k=L(12241.31), e='=[cc_amt]-([ecl_tot]-[ecl_tot@p])')
aq.row('wo_pct', 'Write-offs / opening gross loans (%)', f='=[wo_g]/[gross@p]', fmt=PCT)
aq.row('cc_a', 'Credit cost / average AUM (%) - company basis', f='=[PL!cc]', fmt=PCT, bold=True)
aq.row('cc_l', 'Credit cost / average gross on-book loans (%)', f='=[PL!cc_l]', fmt=PCT)
aq.row('par1', 'PAR 1+ (% of on-book principal, company)', h=[None, None, P(4.92), P(3.72)], fmt=PCT)
aq.row('par90', 'PAR 90+ (% of on-book principal, company)', h=[P(3.3), P(2.5), P(3.70), P(3.12)], fmt=PCT)

aq.section('3. Ind-AS Stage 1 / 2 / 3 (gross carrying and ECL, Rs Cr)', years=True, k='FY22A memo')
aq.row('s1g', 'Stage 1 - gross', h=L(558989.93, 785120.85, 845085.75, 941085.83), k=L(474351.89))
aq.row('s2g', 'Stage 2 - gross', h=L(2018.35, 5737.68, 9037.28, 4566.79), k=L(5280.63))
aq.row('s3g', 'Stage 3 - gross', h=L(19297.93, 21868.57, 34746.84, 31950.55), k=L(44579.96))
aq.row('s1p', 'Stage 1 - ECL', h=L(1057.62, 2221.57, 4399.41, 3457.98), k=L(1285.51))
aq.row('s2p', 'Stage 2 - ECL', h=L(740.91, 2378.28, 4474.67, 2346.80), k=L(4216.90))
aq.row('s3p', 'Stage 3 - ECL', h=L(10086.49, 12983.35, 21241.90, 22565.36), k=L(28970.31))
aq.row('s1c', 'Stage 1 coverage (%)', hf='=[s1p]/[s1g]', kf='=[s1p]/[s1g]', fmt=PCT)
aq.row('s2c', 'Stage 2 coverage (%)', hf='=[s2p]/[s2g]', kf='=[s2p]/[s2g]', fmt=PCT)
aq.row('s2s', 'Stage 2 share of gross loans (%)', hf='=[s2g]/[gross]', kf='=[s2g]/[gross]', fmt=PCT)
aq.row('chk_net', 'Check: gross - ECL - balance-sheet net loans (rounding only)', hf='=ROUND([gross]-[ecl_tot]-[BS!loans],1)',
       kf='=ROUND([gross]-[ecl_tot]-[BS!loans],1)')

aq.section('4. NPA Movement (RBI disclosure, Rs Cr)', years=True, k='FY22A memo')
aq.row('m_open', 'Gross NPA - opening', h=L(41195.29, 18541.73, 19777.28, 32290.62), k=L(47196.37))
aq.row('m_add', 'Additions', h=L(40576.76, 14438.48, 61598.64, 58918.35), k=L(5809.84))
aq.row('m_red', 'Reductions (recoveries, upgrades, write-offs)', h=L(63230.32, 13202.93, 49085.30, 61474.14), k=L(11810.92))
aq.row('m_close', 'Gross NPA - closing (RBI basis)', hf='=[m_open]+[m_add]-[m_red]', kf='=[m_open]+[m_add]-[m_red]', bold=True)
aq.row('m_slip', 'Gross additions / opening gross loans (%)', hf='=[m_add]/[gross@p]', fmt=PCT)
aq.row('nnpa_rbi', 'Net NPA / net advances (%, RBI basis)', h=P(1.49, 0.99, 1.39, 0.85), k=P(2.47), fmt=PCT)
aq.note('The cycle: COVID stress written off in FY22A-23A (gross Stage 3 8.5% to 3.3%); the FY25 industry-wide microfinance '
        'stress took credit cost to 4.6% of AUM in FY25A and 3.8% in FY26A; slippages fell to Rs 103 Cr in H1FY27 (Rs 317 Cr '
        'in H1FY26). Sep-26: PAR 90 1.9%, Stage-3 coverage 91%, Stage-2 coverage 62%, on-book provisions Rs 263 Cr including a '
        'Rs 50 Cr management overlay (RBI requirement Rs 152 Cr).')

###############################################################################
# Capital Adequacy
###############################################################################
ca = Sheet('CA', 'CAPITAL ADEQUACY - STANDALONE (Rs Cr)')
ca.note('Tier I, Tier II and risk-weighted assets in rupees from the analytical-ratios notes (AR2026, AR2025, AR2024, AR2023). '
        'FY22A: ratios only. FY27E-30E: Tier I = net worth (excluding warrant money until conversion) less investment in '
        'subsidiaries above 10% of that net worth, less other deductions held at the FY26A residual; RWA = total assets x '
        'risk density. The deduction follows the NBFC owned-fund / Tier I definition as a house approximation (loans to '
        'group companies and the treatment of warrant money are not separately verified).')
ca.header(k='FY22A memo')
ca.section('1. Capital Base')
ca.row('nw_el', 'Net worth eligible (excludes warrant money until the shares are issued)',
       h=[None, None, '=[BS!nw]', '=[BS!nw]'], e='=[BS!nw]-[BS!warr_paid]')
ca.row('sub_inv', 'Investment in subsidiaries', h=[None, None, '=[BS!inv_sub]', '=[BS!inv_sub]'],
       e='=[sub_inv@p]+[BS!a_subinf]')
ca.row('ded_sub', 'Less: subsidiary investment above 10% of eligible net worth', h=[None, None, '=MAX(0,[sub_inv]-10%*[nw_el])',
       '=MAX(0,[sub_inv]-10%*[nw_el])'], e='=MAX(0,[sub_inv]-10%*[nw_el])')
ca.row('ded_oth', 'Less: other deductions and adjustments (A: residual; E: held at FY26A)',
       h=[None, None, '=[nw_el]-[ded_sub]-[t1]', '=[nw_el]-[ded_sub]-[t1]'], e='=[ded_oth@p]')
ca.row('t1', 'Tier I capital', h=L(122559.70, 203553.64, 222210.75, 223588.15), e='=[nw_el]-[ded_sub]-[ded_oth]',
       bold=True)
ca.row('t1_nw', 'Memo: Tier I / accounting net worth (x)', f='=[t1]/[BS!nw]', fmt=XR)
ca.row('t2', 'Tier II capital', h=L(6233.76, 10923.73, 5664.46, 14198.18), e='=[a_t2]')
ca.row('a_t2', 'Tier II assumption (sub-debt eligible portion and standard provisions)', e=[360.0, 380.0, 370.0, 340.0])
ca.row('tc', 'Total capital', f='=[t1]+[t2]', bold=True)
ca.section('2. Risk-Weighted Assets', years=True, k='FY22A memo')
ca.row('ta', 'Total assets', f='=[BS!ta]', kf='=[BS!ta]')
ca.row('dens', 'Risk density: RWA / total assets (%)', hf='=[rwa]/[ta]', e=P(73, 74, 75, 75), fmt=PCT)
ca.row('rwa', 'Risk-weighted assets', h=L(483749.80, 775323.52, 881451.14, 936565.67), e='=[dens]*[ta]', bold=True)
ca.row('rwa_g', 'RWA growth (%)', f='=IFERROR([rwa]/[rwa@p]-1,"n/m")', fmt=PCT)
ca.section('3. Ratios', years=True, k='FY22A memo')
ca.row('t1r', 'Tier I (%)', f='=[t1]/[rwa]', k=P(23.25), fmt=PCT)
ca.row('t2r', 'Tier II (%)', f='=[t2]/[rwa]', k=P(4.59), fmt=PCT)
ca.row('crar', 'CRAR - total capital adequacy (%)', f='=[t1r]+[t2r]', kf='=[t1r]+[t2r]', fmt=PCT, bold=True, shade=True)
ca.row('crar_rep', 'CRAR as reported', h=P(26.62, 27.66, 25.85, 25.39), k=P(27.84), fmt=PCT)
ca.row('crar_min', 'Regulatory minimum CRAR for NBFC-MFI', f='=0.15', fmt=PCT)
ca.row('lev', 'Leverage: total assets / net worth (x)', f='=[ta]/[BS!nw]', kf='=[ta]/[BS!nw]', fmt=XR)
ca.row('de', 'Debt / equity (x)', f='=[BS!borr_tot]/[BS!nw]', kf='=[BS!borr_tot]/[BS!nw]', fmt=XR)
ca.note('Sep-26 CRAR 27.9% (26.7% Jun-26), helped by subordinated debt raised in H1FY27 (balance Rs 480 Cr against Rs 211 Cr at '
        'Mar-26). CRAR stays well above the 15% minimum through FY30E; apart from the promoter warrants no raise is modelled.')

###############################################################################
# Quarterly (Rs Cr; statutory inputs typed as =Rs lakh/100)
###############################################################################
qt = Sheet('QT', 'QUARTERLY TREND - Q1FY26 to Q2FY27 (Rs Cr)', width_a=66, col_w=12)
QX = ['H', 'I', 'J', 'K', 'L']
qt.ws['A2'] = ('Standalone P&L from the quarterly result filings (latest comparatives); operating and asset-quality data from the '
               'investor presentations and calls. Blue = typed input; black = formula. n.d. = not disclosed / not extracted.')
qt.ws['A2'].font = F('note')
qt.r = 3
qt.header(QL + ['QoQ', 'YoY', 'H1FY26', 'H1FY27', 'H1 YoY'], QC + QX, first='Rs Cr unless stated')
qt.ws.freeze_panes = 'B4'
QFLOW = []


def qin(key, label, vals, lakh=False, fmt=NUM, bold=False, change=None, h1=None, shade=False):
    """change: 'g' growth | 'bp' basis points | None; h1: 'sum' | 'last' | None."""
    r = qt.row(key, label, fmt=fmt, bold=bold, shade=shade)
    for c, v in zip(QC, vals):
        if v is None:
            qt.ws[f'{c}{r}'] = 'n.d.'
            qt.ws[f'{c}{r}'].font = F('note')
            qt.ws[f'{c}{r}'].alignment = Alignment(horizontal='right')
            continue
        qt.pending.append((r, c, (f'={v}/100' if lakh else v), fmt, bold))
    QFLOW.append((key, r, change, h1, fmt, bold, shade, [v is not None for v in vals]))
    return r


def qf(key, label, tmpl, fmt=NUM, bold=False, change=None, h1=None, cols=QC, shade=False):
    r = qt.row(key, label, fmt=fmt, bold=bold, shade=shade)
    for c in cols:
        qt.pending.append((r, c, tmpl, fmt, bold))
    QFLOW.append((key, r, change, h1, fmt, bold, shade, [c in cols for c in QC]))
    return r


def money(key, label, vals, **kw):
    return qin(key, label, vals, lakh=True, change=kw.pop('change', 'g'), h1=kw.pop('h1', 'sum'), **kw)


qt.section('1. Standalone Statement of Profit & Loss (statutory)')
money('int', 'Interest income', [55578.88, 55428.99, 54061.49, 56368.46, 63202.99, 65742.78], bold=True)
money('da', 'Net gain on derecognition (direct assignment)', [4544.08, 6400.62, 9366.12, 12984.44, 9241.73, 12540.65])
money('fv', 'Net gain / (loss) on fair value changes (incl. derivatives)', [3242.96, 8938.00, 2689.68, 11226.41, -5711.19, 2519.74])
money('fee', 'Fees & commission income', [215.66, 161.62, 217.56, 403.25, 258.20, 239.91])
money('rent', 'Rental income', [37.45, 38.41, 36.20, 41.21, 43.25, 41.54])
money('oop', 'Other operating income', [40.93, 54.23, 33.39, 133.65, 55.82, 67.68])
money('oi', 'Other income', [56.45, 50.36, 55.90, 55.86, 54.66, 58.82])
qf('ti', 'Total income', '=[int]+[da]+[fv]+[fee]+[rent]+[oop]+[oi]', bold=True, shade=True, change='g', h1='sum')
money('ic', 'Interest cost', [23855.29, 23837.06, 23821.22, 25085.23, 26888.82, 28295.81])
money('fx', 'Effect of exchange-rate changes', [2818.17, 7414.44, 1812.91, 9263.06, -6242.84, -410.67])
money('imp', 'Impairment on financial instruments', [13463.63, 13294.27, 11908.13, 7536.07, 10014.89, 8319.37])
money('emp', 'Employee benefits expense', [13703.61, 14535.96, 14424.14, 16053.70, 15716.41, 16131.14])
money('dep', 'Depreciation & amortisation', [536.68, 596.91, 702.21, 747.03, 642.64, 687.28])
money('oe', 'Other expenses', [3876.17, 4704.71, 4665.98, 4437.99, 4329.93, 5357.77])
qf('texp', 'Total expenses', '=[ic]+[fx]+[imp]+[emp]+[dep]+[oe]', bold=True, change='g', h1='sum')
qf('pbt', 'Profit before tax', '=[ti]-[texp]', bold=True, shade=True, change='g', h1='sum')
money('tax_c', 'Current tax (incl. earlier years)', [2117.53, -318.98, -38.96, 164.28, 4239.13, 4527.47], change=None)
money('tax_d', 'Deferred tax', [-914.81, 1819.60, 2099.85, 4231.11, -472.20, 1141.66], change=None)
qf('tax', 'Total tax expense', '=[tax_c]+[tax_d]', change='g', h1='sum')
qf('pat', 'Profit after tax', '=[pbt]-[tax]', bold=True, shade=True, change='g', h1='sum')
money('pat_rep', 'PAT as reported', [4260.14, 5188.26, 7064.86, 13694.81, 12028.68, 17161.29], change=None)
qf('chk_pat', 'CHECK: computed PAT - reported', '=ROUND([pat]-[pat_rep],2)', h1='sum')
money('oci', 'Other comprehensive income', [-1584.10, -460.31, -41.85, 420.42, -797.23, -239.70], change=None)
qin('eps', 'EPS - basic (Rs, not annualised)', [3.87, 4.72, 6.42, 12.45, 10.94, 15.59], change='g', h1='sum')

qt.section('2. Operating Profit Build (company basis)')
qf('nii_int', 'NII (interest income - interest cost)', '=[int]-[ic]', change='g', h1='sum')
qf('nti', 'Net total income (total income - finance cost) = company "NII"', '=[ti]-[ic]-[fx]', bold=True, shade=True,
   change='g', h1='sum')
qf('opex', 'Operating expenses', '=[emp]+[dep]+[oe]', change='g', h1='sum')
qf('ppop', 'Pre-provision operating profit', '=[nti]-[opex]', bold=True, change='g', h1='sum')
qf('core', 'PPOP excluding assignment gain', '=[ppop]-[da]', change='g', h1='sum')
qin('co_nii', 'Company-reported NII', [370, 398, 408, 469, 465, 533], change='g', h1='sum', fmt=NUM0)
qin('co_ppop', 'Company-reported PPOP', [189, 200, 210, 256, 258, 311], change='g', h1='sum', fmt=NUM0)
qf('chk_nii', 'CHECK: computed - company NII (rounding, within 1)', '=ROUND([nti]-[co_nii],0)')

qt.section('3. Business Volumes & Franchise (standalone)')
qin('aum', 'Standalone AUM', [10956, 11044, 11482, 12853, 13312, 13608], fmt=NUM0, bold=True, shade=True, change='g', h1='last')
qin('onb', 'On-book portfolio', [8668, 8321, 8589, 9539, 10035, 10157], fmt=NUM0, change='g', h1='last')
qin('offb', 'Off-book portfolio', [2288, 2723, 2892, 3314, 3277, 3451], fmt=NUM0, change='g', h1='last')
qf('off_p', 'Off-book share of AUM', '=[offb]/[aum]', fmt=PCT, change='bp', h1='last')
qin('disb', 'Disbursements', [2065, 2421, 2896, 3820, 3008, 3101], fmt=NUM0, bold=True, change='g', h1='sum')
qin('br', 'Branches', [1487, 1616, 1817, 1841, 1863, 1876], fmt=NUM0, change='g', h1='last')
qin('emps', 'Employees', [14944, 15343, 16411, 16212, 16560, 16535], fmt=NUM0, change='g', h1='last')
qin('lo', 'Loan officers (as disclosed)', [None, None, None, 11867, 12511, 11122], fmt=NUM0, change='g')
qin('newc', 'New clients added (lakh)', [1.6, 1.5, 1.9, 2.5, 2.2, 1.9], fmt=NUM1, change='g', h1='sum')
qf('aum_br', 'AUM per branch (Rs Cr)', '=[aum]/[br]', change='g', h1='last')

qt.section('4. Computed Ratios (annualised, on average AUM - company definitions)')
C5 = QC[1:]
qf('c_nim', 'NIM: net total income / average AUM', '=[nti]*4/AVERAGE([aum@p],[aum])', fmt=PCT, bold=True, change='bp', cols=C5)
qf('c_opx', 'Opex / average AUM', '=[opex]*4/AVERAGE([aum@p],[aum])', fmt=PCT, change='bp', cols=C5)
qf('c_cc', 'Credit cost / average AUM', '=[imp]*4/AVERAGE([aum@p],[aum])', fmt=PCT, bold=True, change='bp', cols=C5)
qf('cti', 'Cost to income', '=[opex]/[nti]', fmt=PCT, change='bp')
qf('etr', 'Effective tax rate', '=[tax]/[pbt]', fmt=PCT, change='bp')
qf('da_pbt', 'Assignment gain / PBT', '=[da]/[pbt]', fmt=PCT, change='bp')
qf('c_roe', 'RoE (annualised, on average net worth)', '=[pat]*4/AVERAGE([nw@p],[nw])', fmt=PCT, change='bp', cols=C5)

qt.section('5. Company-Reported Standalone Ratios (latest presentation of each quarter)')
for key, lab, vals in [
        ('r_yld', 'Gross yield', [21.87, 23.2, 23.0, 23.7, 22.5, 24.3]),
        ('r_cof', 'Financial cost ratio', [8.71, 8.7, 8.5, 8.2, 8.2, 8.4]),
        ('r_nim', 'NIM', [13.16, 14.5, 14.5, 15.4, 14.3, 15.8]),
        ('r_opex', 'Operating expense ratio', [6.51, 7.2, 7.0, 7.0, 6.3, 6.6]),
        ('r_llr', 'Loan loss ratio', [4.84, 4.8, 4.2, 2.5, 3.1, 2.5]),
        ('r_cti', 'Cost to income', [48.91, 49.8, 48.5, 45.3, 44.5, 41.6]),
        ('r_roa', 'Return on assets', [1.51, 1.8, 2.3, 4.3, 3.6, 4.9]),
        ('r_roe', 'Return on equity', [5.97, 7.2, 9.6, 17.9, 15.1, 20.6])]:
    qin(key, lab, P(*vals), fmt=PCT, change='bp', bold=key in ('r_nim', 'r_roa'))
qin('mcob', 'Marginal cost of borrowing', [None, None, None, P(10.82), P(10.52), P(10.28)], fmt=PCT, change='bp')

qt.section('6. Asset Quality & Provisions (on-book, company basis)')
for key, lab, vals in [
        ('par1', 'PAR 1+', [5.8, 5.8, 4.7, 3.7, 3.0, 2.9]), ('par30', 'PAR 30+', [5.0, 4.9, 4.1, 3.6, 2.6, 2.5]),
        ('par60', 'PAR 60+', [4.4, 4.2, 3.7, 3.4, 2.4, 2.2]), ('gnpa', 'GNPA (PAR 90+)', [3.7, 3.5, 3.3, 3.1, 2.2, 1.9]),
        ('nnpa', 'NNPA', [1.4, 1.2, 1.1, 0.9, 0.3, 0.2]),
        ('pcr_all', 'Overall provision coverage (provisions / GNPA)', [97, 105, 95, 92, 115, 133])]:
    qin(key, lab, P(*vals), fmt=PCT, change='bp', h1='last', bold=key == 'gnpa')
qin('pcr3', 'Stage-3 coverage', [None, None, P(67), P(73), P(85), P(91)], fmt=PCT, change='bp')
qin('ecl', 'On-book provisions (Rs Cr)', [None, None, None, 273, 252, 263], fmt=NUM0, change='g')
qin('overlay', 'of which: management overlay (Rs Cr)', [8, 13, None, 21, 36, 50], fmt=NUM0, change='g')
qf('cc_xo', 'Credit cost / avg AUM excluding the quarter\'s overlay build',
   '=([imp]-([overlay]-[overlay@p]))*4/AVERAGE([aum@p],[aum])', fmt=PCT, change='bp', cols=['F', 'G'])

qt.section('7. Standalone Balance Sheet (half-year ends only)')


def bsq(key, label, sep25, mar26, sep26, **kw):
    return qin(key, label, [None, sep25, None, mar26, None, sep26], lakh=True, change=kw.pop('change', 'g'), h1='last', **kw)


bsq('b_cash', 'Cash & bank balances', 229036.83, 204256.60, 214459.31)
bsq('b_loans', 'Loans (net)', 815705.75, 949233.03, 1013111.24, bold=True)
bsq('b_inv', 'Investments', 127473.15, 118677.66, 139922.48)
bsq('b_der', 'Derivative assets', 12451.80, 27039.52, 22474.53)
bsq('b_oth', 'Fixed and other assets', 19089.32, 20421.10, 23287.87)
qf('b_ta', 'Total assets', '=[b_cash]+[b_loans]+[b_inv]+[b_der]+[b_oth]', bold=True, shade=True, change='g', h1='last',
   cols=['C', 'E', 'G'])
bsq('b_debt', 'Debt securities', 132180.40, 131477.31, 129981.64)
bsq('b_borr', 'Borrowings', 703592.51, 800642.76, 818668.38)
bsq('b_sub', 'Subordinated liabilities', 16459.99, 21099.23, 47954.45)
bsq('b_othl', 'Other liabilities & provisions', 59779.37, 53525.79, 72956.93)
qin('nw', 'Net worth', [2870, 2917, 2988, 3129, 3243, 3437], fmt=NUM0, bold=True, change='g', h1='last')
qf('chk_bs', 'CHECK: assets - liabilities & equity (net worth rounded to Rs 1 Cr)',
   '=ROUND([b_ta]-[b_debt]-[b_borr]-[b_sub]-[b_othl]-[nw],0)', cols=['C', 'E', 'G'])
qf('de', 'Debt / equity (x)', '=([b_debt]+[b_borr]+[b_sub])/[nw]', fmt=XR, cols=['C', 'E', 'G'])
qin('crar', 'CRAR', P(26.04, 26.5, 24.8, 25.4, 26.7, 27.9), fmt=PCT, bold=True, change='bp', h1='last')
qf('bvps', 'Book value per share, standalone (Rs; shares 11.00 / 11.01 Cr)',
   '=[nw]/IF(COLUMN()>=6,11.0058,10.9988)', change='g', h1='last')

qt.section('8. Consolidated Memo')
qin('c_aum', 'Consolidated AUM', [12499, 12687, 13341, 15174, 15935, 16589], fmt=NUM0, bold=True, change='g', h1='last')
qin('c_shfl', 'Satin Housing Finance AUM', [961, 1022, 1101, 1267, 1263, 1219], fmt=NUM0, change='g', h1='last')
qin('c_sfl', 'Satin Finserv AUM', [582, 621, 759, 1054, 1360, 1761], fmt=NUM0, change='g', h1='last')
qin('c_disb', 'Consolidated disbursements', [2242, 2626, 3227, 4420, 3495, 3697], fmt=NUM0, change='g', h1='sum')
qin('c_br', 'Consolidated branches', [1599, 1713, 1987, 2015, 2041, 2075], fmt=NUM0, change='g', h1='last')
money('c_ti', 'Total income', [70783.92, 78546.96, 74501.42, 92255.11, 76474.53, 92922.90])
money('c_ic', 'Interest cost', [26892.02, 27013.21, 27105.60, 28821.01, 31334.43, 33915.97])
money('c_fx', 'Effect of exchange-rate changes', [2818.17, 7414.44, 1812.91, 9263.06, -6242.84, -410.67], change=None)
money('c_imp', 'Impairment', [14287.97, 14333.55, 13068.76, 7804.34, 10612.07, 8957.96])
money('c_opex', 'Operating expenses', [20977.80, 22915.91, 23202.47, 25150.79, 24651.20, 26995.48])
qf('c_nti', 'Net total income', '=[c_ti]-[c_ic]-[c_fx]', change='g', h1='sum')
qf('c_ppop', 'PPOP', '=[c_nti]-[c_opex]', bold=True, change='g', h1='sum')
qf('c_pbt', 'Profit before tax', '=[c_ppop]-[c_imp]', change='g', h1='sum')
money('c_pat', 'Consolidated PAT', [4509.98, 5315.57, 7190.86, 16204.57, 12264.56, 17590.35], bold=True)
money('c_pbt_rep', 'Consolidated PBT as reported', [5807.96, 6869.85, 9311.68, 21215.91, 16119.67, 23464.16], change=None)
qf('c_chk', 'CHECK: computed - reported PBT', '=ROUND([c_pbt]-[c_pbt_rep],2)')
qt.note('Yield, financial cost, NIM and cost-to-income in section 5 are company figures adjusted for derivative MTM and forex. '
        'Q1FY26 ratios are the regrouped figures shown with Q1FY27; Q2FY26-Q4FY26 are from the Q2FY27 charts (one decimal), '
        'Q3FY26 cost to income from the Q4FY26 presentation. Computed ratios use the statutory lines and tie closely. '
        'Large quarterly swings in the fair-value and forex lines largely offset each other (hedged foreign borrowings).')

# QoQ / YoY / H1 columns
for key, r, change, h1, fmt, bold, shade, have in QFLOW:
    def put(col, formula, nf):
        c = qt.ws[f'{col}{r}']
        c.value = formula
        c.font = F('x', bold)
        c.number_format = nf
        if shade:
            c.fill = FILL_KEY
    if change == 'g':
        if have[5] and have[4]:
            put('H', f'=IFERROR(IF(F{r}<0,"n/m",G{r}/F{r}-1),"n/m")', PCT)
        if have[5] and have[1]:
            put('I', f'=IFERROR(IF(C{r}<0,"n/m",G{r}/C{r}-1),"n/m")', PCT)
    elif change == 'bp':
        if have[5] and have[4]:
            put('H', f'=ROUND((G{r}-F{r})*10000,0)', BPS)
        if have[5] and have[1]:
            put('I', f'=ROUND((G{r}-C{r})*10000,0)', BPS)
    if h1 == 'sum' and fmt != PCT:
        put('J', f'=B{r}+C{r}', fmt)
        put('K', f'=F{r}+G{r}', fmt)
        if change == 'g':
            put('L', f'=IFERROR(IF(J{r}<0,"n/m",K{r}/J{r}-1),"n/m")', PCT)
    elif h1 == 'last' and have[1] and have[5]:
        put('J', f'=C{r}', fmt)
        put('K', f'=G{r}', fmt)
        if change == 'g':
            put('L', f'=IFERROR(K{r}/J{r}-1,"n/m")', PCT)
        elif change == 'bp':
            put('L', f'=ROUND((K{r}-J{r})*10000,0)', BPS)
for c in 'HIJKL':
    qt.ws.column_dimensions[c].width = 11

###############################################################################
# Ratios (Rs Mn)
###############################################################################
rt = Sheet('RT', 'SATIN CREDITCARE - RATIO ANALYSIS (STANDALONE)')
rt.ws['A3'] = 'CMP (Rs)'
rt.ws['A3'].font = F('x', True)
rt.ws['B3'] = EXISTING_CMP if EXISTING_CMP is not None else 255.7
rt.ws['B3'].font = F('input', True)
rt.ws['B3'].number_format = NUM
rt.ws['C3'] = '<- manual: NSE price of 27-Nov-2026 (Rs 255.7); update with a live quote'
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
mn('ic', 'Interest cost', 'PL!fc_int')
mn('nii', 'Net interest income', 'PL!nii', True)
mn('nonint', 'Non-interest income, net of forex effect', 'PL!nonint')
mn('nti', 'Net total income', 'PL!nti', True)
mn('opex', 'Total operating expenditure', 'PL!opex')
mn('ppop', 'Pre-provision operating profit', 'PL!ppop', True)
mn('imp', 'Impairment', 'PL!imp')
mn('pbt', 'Profit before tax', 'PL!pbt')
mn('tax', 'Tax', 'PL!tax')
mn('pat', 'Profit after tax', 'PL!pat', True)

rtsec('Balance Sheet (Rs Mn)')
mn('esc', 'Equity capital', 'BS!esc')
mn('oeq', 'Other equity', 'BS!oth_eq')
mn('nw', 'Net worth', 'BS!nw', True)
mn('borr', 'Total borrowings', 'BS!borr_tot')
mn('othl', 'Other liabilities & provisions', 'BS!oth_l')
mn('tl', 'Total liabilities & equity', 'BS!tl', True)
mn('loans', 'Advances (net)', 'BS!loans')
mn('inv', 'Investments', 'BS!inv')
mn('der', 'Derivative assets', 'BS!deriv')
mn('fa', 'Fixed assets', 'BS!fa')
mn('otha', 'Other assets', 'BS!oth_a')
mn('cash', 'Cash & bank balances', 'BS!cash')
mn('ta', 'Total assets', 'BS!ta', True)
mn('aum', 'Memo: standalone AUM', 'DA!aum', True)
mn('disb', 'Memo: disbursements', 'DA!disb')

rtsec('Growth Matrix (%, YoY)')
for key, label in [('int', 'Interest income'), ('ic', 'Interest cost'), ('nii', 'Net interest income'),
                   ('nti', 'Net total income'), ('opex', 'Operating expenditure'), ('ppop', 'PPOP'), ('imp', 'Impairment'),
                   ('pbt', 'PBT'), ('pat', 'PAT'), ('nw', 'Net worth'), ('borr', 'Borrowings'), ('loans', 'Advances'),
                   ('ta', 'Total assets'), ('aum', 'AUM'), ('disb', 'Disbursements')]:
    rt.row('g_' + key, label + ' growth', f=f'=IFERROR([{key}]/[{key}@p]-1,"n/m")', fmt=PCT)

rtsec('Asset Quality')
rt.row('gnpa', 'Gross Stage 3 (%)', f='=[AQ!gnpa_p]', kf='=[AQ!gnpa_p]', fmt=PCT)
rt.row('nnpa', 'NNPA (%)', f='=[AQ!nnpa_p]', kf='=[AQ!nnpa_p]', fmt=PCT)
rt.row('pcr', 'Stage-3 coverage (%)', f='=[AQ!pcr]', kf='=[AQ!pcr]', fmt=PCT)
rt.row('cc', 'Credit cost / average AUM (%)', f='=[PL!cc]', fmt=PCT)
rt.row('ccl', 'Credit cost / average gross loans (%)', f='=[PL!cc_l]', fmt=PCT)

rtsec('Yields, Costs & Margins')
rt.row('yld', 'Yield on average net loans (%, portfolio interest)', f='=[SP!yld]', fmt=PCT)
rt.row('cof', 'Cost of borrowings (%, interest cost / average borrowings)', f='=[SP!cof]', fmt=PCT)
rt.row('spr', 'Spread (%)', f='=[yld]-[cof]', fmt=PCT, bold=True)
rt.row('nim_iea', 'NIM (%) = NII / Average Interest Earning Assets', f='=[nii]/(AVERAGE([BS!iea@p],[BS!iea])*10)', fmt=PCT,
       bold=True, shade=True)
rt.row('nim_aum', 'NIM, company basis (net total income / average AUM)', f='=[PL!nim]', fmt=PCT, bold=True)
rt.row('niita', 'NII / average total assets (%)', f='=[nii]/AVERAGE([ta@p],[ta])', fmt=PCT)
rt.row('ntita', 'Net total income / average total assets (%)', f='=[nti]/AVERAGE([ta@p],[ta])', fmt=PCT)
rt.note('The first NIM follows the CreditAccess Grameen model and feeds the valuation file: interest income less interest '
        'cost (no assignment gain) over average net loans plus all investments. Most of the investments here are equity in '
        'subsidiaries, which earns no interest (lowers the figure), and cash is left out although its interest is in income '
        '(raises it). The company-basis NIM includes assignment gains and is the one management guides (about 14.5%).')

rtsec('Operating, Leverage & Capital')
rt.row('cti', 'Cost to income (%)', f='=[PL!cti]', fmt=PCT)
rt.row('opa', 'Opex / average AUM (%)', f='=[PL!opx_aum]', fmt=PCT)
rt.row('dashare', 'Assignment gain / PBT (%)', f='=[PL!da]/[PL!pbt]', fmt=PCT)
rt.row('de', 'Debt-equity (x)', f='=[borr]/[nw]', kf='=[borr]/[nw]', fmt=XR)
rt.row('lev', 'Leverage: total assets / net worth (x)', f='=[ta]/[nw]', kf='=[ta]/[nw]', fmt=XR)
rt.row('crar', 'CRAR (%)', f='=[CA!crar]', kf='=[CA!crar]', fmt=PCT)
rt.row('t1', 'Tier I (%)', f='=[CA!t1r]', fmt=PCT)

rtsec('Valuation Table - Standalone')
rt.row('v_pat', 'Net profit (Rs Mn)', f='=[pat]', bold=True)
rt.row('v_sh', 'Period-end shares (Mn, FV Rs 10)', f='=[BS!shares]*10', kf='=[BS!shares]*10')
rt.row('v_eps', 'EPS (Rs)', f='=[PL!eps]', bold=True)
rt.row('v_epsg', 'EPS growth (%)', f='=IFERROR([PL!eps]/[PL!eps@p]-1,"n/m")', fmt=PCT)
rt.row('v_pe', 'P/E (x)', f='=IF(ISNUMBER($B$3),$B$3/[v_eps],"n.m.")', fmt=XR)
rt.row('v_bv', 'Book value per share (Rs), fully diluted for unconverted warrants',
       f='=([nw]+[BS!warr_due]*10)/([v_sh]+[BS!warr]*10)', kf='=([nw]+[BS!warr_due]*10)/([v_sh]+[BS!warr]*10)')
rt.row('v_pbv', 'P/BV (x)', f='=IF(ISNUMBER($B$3),$B$3/[v_bv],"n.m.")', fmt=XR)
rt.row('v_abv', 'Adjusted BV per share (Rs) = (net worth - net Stage 3) / shares',
       f='=([nw]+[BS!warr_due]*10-[AQ!nnpa]*10)/([v_sh]+[BS!warr]*10)',
       kf='=([nw]+[BS!warr_due]*10-[AQ!nnpa]*10)/([v_sh]+[BS!warr]*10)')
rt.row('v_pabv', 'P/ABV (x)', f='=IF(ISNUMBER($B$3),$B$3/[v_abv],"n.m.")', fmt=XR)
rt.row('v_roaa', 'RoAA (%)', f='=[pat]/AVERAGE([ta@p],[ta])', fmt=PCT, bold=True, shade=True)
rt.row('v_roae', 'RoAE (%)', f='=[pat]/AVERAGE([nw@p],[nw])', fmt=PCT, bold=True, shade=True)
rt.row('v_dps', 'Dividend per share (Rs)', f='=[PL!dps]')

rtsec('Valuation Table - Consolidated')
rt.row('cv_pat', 'Consolidated PAT (Rs Mn)', f='=[SP!c_pat]*10', bold=True)
rt.row('cv_eps', 'Consolidated EPS (Rs)', f='=[SP!c_eps]', bold=True)
rt.row('cv_pe', 'P/E (x)', f='=IF(ISNUMBER($B$3),$B$3/[cv_eps],"n.m.")', fmt=XR)
rt.row('cv_bv', 'Consolidated book value per share (Rs)', f='=[SP!c_bvps]')
rt.row('cv_pbv', 'P/BV (x)', f='=IF(ISNUMBER($B$3),$B$3/[cv_bv],"n.m.")', fmt=XR)
rt.row('cv_abv', 'Adjusted BV per share (Rs), less standalone net Stage 3',
       f='=[cv_bv]-[AQ!nnpa]/([BS!shares]+[BS!warr])')
rt.row('cv_pabv', 'P/ABV (x)', f='=IF(ISNUMBER($B$3),$B$3/[cv_abv],"n.m.")', fmt=XR)
rt.row('cv_roe', 'Consolidated RoAE (%)', hf='=[SP!c_roe]', e='=[SP!c_roe]', fmt=PCT)
rt.note('EPS: reported basic for actuals; PAT / period-end shares for forecasts. FY23A standalone figures are inflated by a '
        'Rs 352 Cr fair-value gain on subsidiaries; FY23A consolidated RoE is not computed. P/E and P/BV on '
        'historical columns use the current price and are for reference only.')

rtsec('Du Pont Decomposition (% of average total assets)')


def dp(key, label, src, bold=False):
    rt.row(key, label, f=f'=[{src}]/AVERAGE([ta@p],[ta])', fmt=PCT, bold=bold)


dp('d_int', 'Interest income', 'int')
dp('d_ic', 'Less: interest cost', 'ic')
rt.row('d_nii', 'Net interest margin', f='=[d_int]-[d_ic]', fmt=PCT)
dp('d_oth', 'Add: non-interest income (net of forex)', 'nonint')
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
es = Sheet('ES', 'SATIN CREDITCARE NETWORK LTD - FINANCIAL MODEL - EXECUTIVE SUMMARY')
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
    ws.row_dimensions[r].height = height or max(15, 13.5 * (len(text) // 105 + 1))
    es.r += 1


es.r = 3
es.note('NBFC-microfinance institution (NSE: SATIN / BSE: 539404). Standalone Ind-AS model with a consolidated memo, Rs Crore '
        '(Ratios tab Rs Mn). FY23A-FY26A audited; FY27E-FY30E rebased to H1FY27 actuals and the Q2FY27 earnings call '
        '(29-Oct-2026). Sources are listed in SATIN_Financial_Data_Extract.md.')
es.section('1. Company Snapshot')
textrow('Business', 'Rural joint-liability-group microfinance lender founded in 1990, fourth largest NBFC-MFI by AUM and '
        'clients (company). Group: Satin Housing Finance, Satin Finserv (MSME), Satin Technologies and Satin Growth '
        'Alternatives (AIF), all wholly owned. 34.1 lakh clients, 2,075 branches, 27 states and 5 UTs (Sep-26, consolidated).')
textrow('Scale & growth', 'Consolidated AUM Rs 15,174 Cr at Mar-26 (+19%) and Rs 16,589 Cr at Sep-26 (+31% YoY); standalone '
        'Rs 13,608 Cr (+23%). Non-microfinance about 20% of consolidated AUM (target 30% by FY2030). Uttar Pradesh 23%, '
        'Assam 16%, Bihar 12% of the standalone on-book portfolio.')
textrow('Profitability', 'FY26A standalone PAT Rs 302 Cr (RoA 2.5%, RoE 10.1%). H1FY27 PAT Rs 292 Cr (+209%), RoA 4.3%, RoE 17.8% '
        'after a Rs 50 Cr overlay; Q2FY27 PAT Rs 172 Cr, NIM 15.8%, opex ratio 6.6%, credit cost 2.5%. Consolidated H1FY27 '
        'PAT Rs 299 Cr.')
textrow('Asset quality', 'PAR 90 1.9% and net 0.2% at Sep-26 (3.5% a year earlier); Stage-3 coverage 91%, total on-book '
        'provisions 133% of GNPA; H1FY27 slippages Rs 103 Cr against Rs 317 Cr.')
textrow('Capital & funding', 'CRAR 27.9% at Sep-26; borrowings Rs 10,033 Cr, debt / equity 2.9x; Rs 4,600 Cr undrawn sanctions and '
        'Rs 2,235 Cr liquidity. 69 active lenders; ICRA A (Stable). Marginal cost of borrowing 10.28%.')
textrow('Ownership & management', 'Promoters ~36% (Trishashna Holdings 34.3% at Mar-26); Florintree Ventures ~11%. CMD Dr H P '
        'Singh. Promoter company subscribed to Rs 100 Cr of warrants at Rs 260 (Aug-26).')

es.section('2. Management Guidance (Q2FY27 call)')
textrow('Growth', 'Consolidated AUM +20-25% in FY27, aiming for the upper end (H1: +9%, ~19% annualised); Rs 32,000 Cr by '
        'FY2030 with ~30% non-microfinance.')
textrow('Margins & cost', 'NIM about 14.5% sustainable through the rate cycle (Q2 15.8% flattered by assignment).')
textrow('Credit', 'Standalone credit cost 3.0-3.5% for FY27 (H1 2.77%); overlay to be built towards about Rs 100 Cr.')
textrow('Returns', 'Standalone RoA 3.5-4.0% for FY27 (H1 4.3% reported).')
textrow('Network', 'About 50 more branches in H2FY27 and 100-150 in FY28.')

es.section('3. Model Output - Standalone unless stated (live-linked)', years=True)


def out(key, label, src, fmt=NUM, bold=False):
    es.row(key, label, f=f'=[{src}]', fmt=fmt, bold=bold)


out('caum', 'Consolidated AUM (Rs Cr)', 'DA!caum', NUM0, True)
out('caumg', 'Consolidated AUM growth', 'DA!caum_g', PCT)
out('aum', 'Standalone AUM (Rs Cr)', 'DA!aum', NUM0)
out('disb', 'Disbursements (Rs Cr)', 'DA!disb', NUM0)
out('loans', 'Net loans (Rs Cr)', 'BS!loans', NUM0)
out('nti', 'Net total income (Rs Cr)', 'PL!nti')
out('ppop', 'PPOP (Rs Cr)', 'PL!ppop')
out('imp', 'Credit cost (Rs Cr)', 'PL!imp')
out('pat', 'PAT (Rs Cr)', 'PL!pat', NUM, True)
out('patg', 'PAT growth', 'PL!pat_g', PCT)
out('cpat', 'Consolidated PAT (Rs Cr)', 'SP!c_pat', NUM, True)
out('nw', 'Net worth (Rs Cr)', 'BS!nw', NUM0)
out('nim_iea', 'NIM (NII / average interest-earning assets)', 'RT!nim_iea', PCT)
out('nim', 'NIM, company basis (on average AUM)', 'PL!nim', PCT)
out('opa', 'Opex / average AUM', 'PL!opx_aum', PCT)
out('cti', 'Cost to income', 'PL!cti', PCT)
out('cc', 'Credit cost / average AUM', 'PL!cc', PCT)
out('gnpa', 'Gross Stage 3', 'AQ!gnpa_p', PCT)
out('nnpa', 'NNPA', 'AQ!nnpa_p', PCT)
out('roa', 'RoAA', 'RT!v_roaa', PCT, True)
out('roe', 'RoAE', 'RT!v_roae', PCT, True)
out('croe', 'Consolidated RoAE', 'RT!cv_roe', PCT)
out('crar', 'CRAR', 'CA!crar', PCT)
out('de', 'Debt / equity (x)', 'CA!de', XR)
out('eps', 'EPS (Rs)', 'RT!v_eps', NUM, True)
out('ceps', 'Consolidated EPS (Rs)', 'RT!cv_eps', NUM)
out('bvps', 'Book value per share (Rs)', 'RT!v_bv')
out('cbvps', 'Consolidated book value per share (Rs)', 'RT!cv_bv')
out('pe', 'P/E at CMP, consolidated (x)', 'RT!cv_pe', XR)
out('pbv', 'P/BV at CMP, standalone (x)', 'RT!v_pbv', XR)
out('cpbv', 'P/BV at CMP, consolidated (x)', 'RT!cv_pbv', XR)
out('cpabv', 'P/ABV at CMP, consolidated (x)', 'RT!cv_pabv', XR)
es.row('chk', 'Balance-sheet CHECK (0 = ties)', f='=[BS!chk]')

es.section('4. Key Judgements & Risks')
textrow('Credit cycle', 'Largest swing factor. The model takes credit cost from 2.8% (FY27E) to 3.2% (FY30E) of average AUM. '
        'Every 50 bp on FY28E average AUM moves FY28E PAT by roughly Rs 60-65 Cr. FY25A showed the downside: credit cost 4.6% '
        'and RoA 2.1%.')
textrow('Assignment & fair-value income', 'Direct-assignment upfront gain was larger than 80% of PBT in FY26A and about 55% in '
        'H1FY27; management treats it as recurring (about 21-23% of funding). A squeeze in bank-partner demand would hit '
        'earnings quickly.')
textrow('Guidance vs model', 'FY27E RoA sits above the 3.5-4.0% guide and credit cost below the 3.0-3.5% guide, following H1 '
        'delivery. Management still intends to add to the overlay in H2.')
textrow('Funding & rates', 'Blended cost of borrowing about 11% (marginal 10.3%) and half the debt floats, so NIM protection '
        'relies on repricing borrowers.')
textrow('Concentration & events', 'UP, Assam and Bihar are about half of the on-book book; state action, floods or elections are '
        'the tail risks.')
textrow('Capital', 'No dividend; retained earnings and the Rs 100 Cr promoter warrants fund growth, so leverage drifts down and '
        'RoE eases after FY27E unless growth is faster than modelled.')

es.section('5. Tab Map')
for name, desc in [
    ('Ratios', 'Rs Mn P&L and balance sheet, growth, asset quality, margins, standalone and consolidated valuation, Du Pont.'),
    ('Segment Profile', 'Loan mix, live yield and funding-cost builds, company ratios, funding and state mix, consolidated memo.'),
    ('PL / BS', 'Audited FY23A-26A (FY22A memo) and FY27E-30E forecast with driver blocks; cash is the balancing item.'),
    ('Disbursement-AUM', 'AUM roll-forward, on / off-book split, disbursements, franchise and consolidated AUM.'),
    ('Quarterly', 'Q1FY26-Q2FY27 with QoQ, YoY, H1 comparison, half-year balance sheets, consolidated memo and checks.'),
    ('Asset Quality', 'Stage 3 / NNPA / coverage, write-offs, stage tables and RBI NPA movement.'),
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
gm['A1'] = 'Satin Creditcare - Q2FY27 management guidance mapped to model drivers'
gm['A1'].font = F('title')
heads = ['Parameter', 'Management guidance (Q2FY27 call, 29-Oct-2026)', 'Model driver (cell)', 'FY27E', 'FY28E',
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
    ('Consolidated AUM growth', '20-25% in FY27, upper end (25%+) indicated', ('DA', 'aum_g'), ('DA', 'caum_g'), PCT,
     'Standalone +19%, SHFL +8%, SFL +118% in FY27E (H1: consolidated +9% since March).'),
    ('Consolidated AUM (Rs Cr)', 'Rs 18,200-18,900 Cr by Mar-27 (as set out in July); Rs 32,000 Cr by FY2030',
     ('DA', 'sfl_g'), ('DA', 'caum'), NUM0, 'FY30E output is on the Disbursement-AUM tab (about Rs 32,800 Cr).'),
    ('Non-microfinance share', 'About 30% of consolidated AUM by FY2030', ('DA', 'sfl_g'), ('DA', 'nonmfi_p'), PCT,
     'Reaches about 30% in FY30E.'),
    ('Standalone AUM growth', 'Opening FY27 guide was 15-20% (May-26), later replaced by the consolidated target',
     ('DA', 'aum_g'), ('DA', 'aum_g'), PCT, '19% / 17%.'),
    ('Disbursements (Rs Cr)', 'Seasonally stronger second half', ('DA', 'disb_g'), ('DA', 'disb'), NUM0,
     '+24% in FY27E (H1: +36%).'),
    ('Branches (standalone)', 'About 50 more in H2FY27; 100-150 in FY28', ('DA', 'br_add'), ('DA', 'br'), NUM0, '+90 / +125.'),
    ('Portfolio yield', 'Reprice borrowers to protect NIM', ('SP', 'yld'), ('SP', 'yld'), PCT, '25.0% / 24.9% on average net loans.'),
    ('Cost of borrowings', 'Marginal cost 10.28%; ~50% floating, repriced half-yearly / annually; no sharp rise expected',
     ('SP', 'r_oth'), ('SP', 'cof'), PCT, '+10 bp on bank borrowings in FY28E.'),
    ('NIM (on average AUM)', '~14.5% sustainable (14.5-15%)', ('SP', 'yld'), ('PL', 'nim'), PCT,
     'FY27E above 14.5% given 14.3% / 15.8% in Q1 / Q2.'),
    ('Direct-assignment gain (Rs Cr)', 'Steady 21-23% of funding through assignment; no one-off income', ('PL', 'a_da'),
     ('PL', 'da'), NUM, 'Driver is gain / average off-book AUM.'),
    ('Opex / average AUM', 'Not guided; branch maturity to lower it (Q2FY27 6.6%)', ('PL', 'a_opex'), ('PL', 'opx_aum'), PCT,
     '6.4% / 6.1%.'),
    ('Cost to income', 'Not guided (Q2FY27 41.6%)', ('PL', 'a_opex'), ('PL', 'cti'), PCT, 'Output.'),
    ('Credit cost / average AUM', 'Standalone 3.0-3.5% for FY27; cross-cycle average 3.3%', ('PL', 'a_cc'), ('PL', 'cc'), PCT,
     'FY27E 2.8% (H1 2.77% incl. overlay) - BELOW the guided range; FY28E 3.0%.'),
    ('Management overlay', 'Rs 50 Cr built; internal target about Rs 100 Cr', ('PL', 'a_cc'), None, None,
     'Not a separate line; contained in the credit-cost rate and the ECL cover.'),
    ('Gross Stage 3', 'Further improvement targeted (PAR 90 1.9% at Sep-26)', ('AQ', 'gnpa_p'), ('AQ', 'gnpa_p'), PCT,
     'Held a little above the current level, rising with normalisation.'),
    ('Stage-3 coverage', '91% at Sep-26', ('AQ', 'pcr'), ('AQ', 'pcr'), PCT, 'Eases towards 70-75% as the buffer normalises.'),
    ('PAT (Rs Cr)', 'Not guided (H1FY27 Rs 292 Cr)', None, ('PL', 'pat'), NUM, 'Output.'),
    ('PAT growth', 'Not guided', None, ('PL', 'pat_g'), PCT, 'Output.'),
    ('RoAA (standalone)', '3.5-4.0% for FY27', None, ('RT', 'v_roaa'), PCT,
     'FY27E ABOVE the range, in line with the H1 4.3% run-rate.'),
    ('RoAE (standalone)', 'Not guided (H1FY27 17.8%)', None, ('RT', 'v_roae'), PCT, 'Output.'),
    ('Consolidated PAT (Rs Cr)', 'Not guided (H1FY27 Rs 299 Cr)', ('SP', 'sub_roa'), ('SP', 'c_pat'), NUM,
     'Subsidiary contribution 0.8% / 1.4% of their average AUM.'),
    ('Capital', 'Rs 100 Cr promoter warrants at Rs 260; Rs 25 Cr received', ('BS', 'a_cap'), ('CA', 'crar'), PCT,
     'Balance and 0.385 Cr shares in FY28E.'),
    ('Debt / equity (x)', 'Not guided (2.9x at Sep-26)', ('BS', 'a_lev'), ('CA', 'de'), XR, 'Output.'),
    ('Tax rate', 'Not guided', ('PL', 'a_etr'), ('PL', 'etr'), PCT, '25.17%.'),
    ('Dividend', 'Not guided; none paid FY22-FY26', None, ('PL', 'dps'), NUM, 'Nil.'),
    ('Watch items', 'Assam floods largely recovered; drought-hit Karnataka and Maharashtra ~1% each; state elections next year; '
     'UPI merchant fee seen as negligible', None, None, None, 'Qualitative only.'),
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
    ws_ = REG[code].ws
    hdr_row = next(r for r in range(1, 12) if ws_[f'B{r}'].value == 'FY23A')
    ws_.freeze_panes = f'B{hdr_row + 1}'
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
