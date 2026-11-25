# -*- coding: utf-8 -*-
"""
Builds "SBI Card - Financial Model.xlsx"

House pattern (companion Aadhar / Aavas / Northern Arc / Poonawalla models), adapted for a
credit-card issuer: Executive Summary, Ratios, Segment Profile, PL, BS, Cards-Spends-AUM
(replaces Disbursement-AUM), Quarterly, Asset Quality, Capital Adequacy + 'Q2FY27 Guidance Map'.
Line items of the user's older model (SBI CARDS AND PAYMENT SERVICES LIMITED Model.xlsm) are
carried across: fee break-up, operating-cost break-up, stage-wise / segment-wise ECL, PD & LGD,
card KPIs and the quarterly ECL block.

SBI Cards and Payment Services Ltd (NSE SBICARD / BSE 543066) - NBFC (State Bank of India
68.6%), one Ind AS 108 segment, no subsidiary, FV Rs 10.  Reports in Rs CRORE; every tab is
Rs Crore except 'Ratios' (Rs Mn).

FY23A-FY26A audited (FY22A opening memo in column K) + FY27E-FY30E forecast.
Forecast rebased to H1FY27 actuals and the Q2FY27 earnings-call guidance (23-Oct-2026).
Sources: SBICARD_Financial_Data_Extract.md (this folder).

The script rebuilds the whole workbook on every run; a CMP typed into Ratios!B3 is carried
forward.  Rows are addressed by KEY (not row number): formula templates use [key] /
[key@p] (previous column) / [SHEET!key] and are resolved after layout.  The last step
recalculates and saves through a separate Excel instance (Windows, pywin32).
"""
import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
OUTFILE = os.path.join(HERE, "SBI Card - Financial Model.xlsx")
CMP_DEFAULT = 575.15          # NSE close 23-Nov-2026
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
PCT = '0.00%;-0.00%;"-"'
PCT1 = '0.0%;-0.0%;"-"'
PCT3 = '0.000%;-0.000%;"-"'
XR = '0.00"x"'
BPS = '+#,##0" bps";-#,##0" bps";"0 bps"'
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
QTR_PREV = {'B': 'M', 'C': 'B', 'D': 'C', 'E': 'D', 'F': 'E', 'G': 'F'}

SHEETS = {'ES': 'Executive Summary', 'RT': 'Ratios', 'SP': 'Segment Profile', 'PL': 'PL', 'BS': 'BS',
          'DA': 'Cards-Spends-AUM', 'QT': 'Quarterly', 'AQ': 'Asset Quality', 'CA': 'Capital Adequacy',
          'GM': 'Q2FY27 Guidance Map'}
ORDER = ['ES', 'RT', 'SP', 'PL', 'BS', 'DA', 'QT', 'AQ', 'CA', 'GM']

wb = openpyxl.Workbook()
wb.remove(wb.active)
TOKEN = re.compile(r'\[(?:([A-Z]{2})!)?([a-z][a-z0-9_]*)(?:@([pA-M]))?\]')
REG = {}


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
            x.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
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

    def note(self, text, height=None, to='I'):
        r = self.r
        self.ws[f'A{r}'] = text
        self.ws[f'A{r}'].font = F('note')
        self.ws[f'A{r}'].alignment = Alignment(wrap_text=True, vertical='top')
        self.ws.merge_cells(f'A{r}:{to}{r}')
        self.ws.row_dimensions[r].height = height or max(26, 13 * (len(text) // 160 + 1))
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

    def put(self, r, col, v, fmt=NUM, bold=False):
        self.pending.append((r, col, v, fmt, bold))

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
                inp = not TOKEN.search(v) and not re.search(r'[A-Z]{1,2}\d', v)
                cell.value = TOKEN.sub(sub, v)
                cell.font = F('input' if inp else 'x', bold)
            else:
                cell.value = v
                cell.font = F('input', bold) if not isinstance(v, str) else F('x', bold)
            cell.number_format = fmt


def G(key):
    return f'=IFERROR([{key}]/[{key}@p]-1,"n/m")'


def avg(key, sh=None):
    p = f'{sh}!' if sh else ''
    return f'AVERAGE([{p}{key}@p],[{p}{key}])'


###############################################################################
# Cards-Spends-AUM
###############################################################################
da = Sheet('DA', 'CARDS, SPENDS & RECEIVABLES BUILD (Rs Cr unless stated)')
da.note('SBI Card has no loan "disbursements"; the franchise engine is new accounts -> cards-in-force -> spends -> '
        'receivables. Historical operating data from the annual reports (FY26 five-year panel, MD&A) and investor '
        'presentations. FY27E-30E: new accounts, attrition, retail spend per card, corporate spend growth and receivables '
        'growth are the primary drivers.')
da.header(k='FY22A memo')

da.section('1. Cards Franchise')
da.row('na', 'New accounts sourced (lakh)', h=[52.0, 43.6, 40.9, 35.9], k=35.7, e=[43.8, 46.5, 49.5, 52.5], bold=True)
da.row('na_g', 'New accounts growth (%, YoY)', f=G('na'), fmt=PCT)
da.row('cif', 'Cards-in-force, year-end (crore)', h=[1.68, 1.89, 2.08, 2.21], k=1.38,
       e='=[cif@p]+[na]/100-[closed]', bold=True, shade=True)
da.row('cif_g', 'Cards-in-force growth (%, YoY)', f=G('cif'), fmt=PCT)
da.row('net_add', 'Net card additions (crore)', f='=[cif]-[cif@p]')
da.row('closed', 'Cards closed / attrited (crore) = opening + new - closing', hf='=[cif@p]+[na]/100-[cif]',
       e='=[attr]*[cif@p]')
da.row('attr', 'Attrition rate (% of opening cards-in-force)', hf='=[closed]/[cif@p]', e=pc([9.5, 10.0, 10.0, 10.0]),
       fmt=PCT)
da.row('avg_cif', 'Average cards-in-force (crore, two-point)', f='=' + avg('cif'), fmt=NUM)
da.row('act30', '30-day retail spend active rate (%)', h=pc([50.3, 50.4, 51.3, 52.5]), k=pc(49.5), fmt=PCT1)
da.row('sbi_sh', 'SBI (banca) channel share of cards-in-force (%) - Mar-26 basis, see note', h=pc([42, 42, None, 36]),
       fmt=PCT1)
da.row('ms_cif', 'Market share - cards-in-force (%, RBI data)', h=pc([19.7, 18.6, 19.0, 18.6]), k=pc(18.7), fmt=PCT1)
da.row('ms_sp', 'Market share - spends (%)', h=pc([18.2, 17.8, 15.7, 18.1]), k=pc(19.2), fmt=PCT1)
da.row('ms_txn', 'Market share - transactions (%)', h=pc([18.2, 17.0, 16.7, 17.7]), fmt=PCT1)
da.row('online', 'Online share of retail spends (%)', h=pc([56.9, 57.9, 58.9, 62.5]), k=pc(54.4), fmt=PCT1)

da.section('2. Spends', years=True, k='FY22A memo')
da.row('sp_ret', 'Retail spends (Rs Cr)', h=[206465, 262501, 308779, 353764], k=146457,
       e='=[rpc]*[avg_cif]*1000', fmt=NUM0)
da.row('sp_corp', 'Corporate spends (Rs Cr; FY22A derived from rounded total)', h=[56034, 67088, 24701, 76595], k=39543,
       e='=[sp_corp@p]*(1+[g_corp])', fmt=NUM0)
da.row('spends', 'Total spends (Rs Cr)', f='=[sp_ret]+[sp_corp]', kf='=[sp_ret]+[sp_corp]', fmt=NUM0, bold=True,
       shade=True)
da.row('ret_g', 'Retail spend growth (%, YoY)', f=G('sp_ret'), fmt=PCT)
da.row('corp_g', 'Corporate spend growth (%, YoY)', f=G('sp_corp'), fmt=PCT)
da.row('sp_g', 'Total spend growth (%, YoY)', f=G('spends'), fmt=PCT)
da.row('corp_sh', 'Corporate share of spends (%)', f='=[sp_corp]/[spends]', kf='=[sp_corp]/[spends]', fmt=PCT)
da.row('rpc', "Retail spend per average card (Rs '000)", hf='=[sp_ret]/[avg_cif]/1000', e='=[rpc@p]*(1+[g_rpc])', fmt=NUM1)
da.row('spc', "Total spend per average card (Rs '000, two-point basis)", f='=[spends]/[avg_cif]/1000', fmt=NUM1)
da.row('spc_rep', "Memo: spend per card as reported (Rs '000, monthly-average basis)", h=[174, 184, 169, 200], k=147,
       fmt=NUM0)

da.section('3. Receivables (the loan book)', years=True, k='FY22A memo')
da.row('rec', 'Gross credit-card receivables, year-end (Rs Cr)', hf='=[AQ!gross]', kf='=[AQ!gross]',
       e='=[rec@p]*(1+[g_rec])', fmt=NUM0, bold=True, shade=True)
da.row('rec_g', 'Receivables growth (%, YoY)', f=G('rec'), fmt=PCT)
da.row('avg_rec', 'Average gross receivables (Rs Cr, two-point)', f='=' + avg('rec'), fmt=NUM0)
da.row('ecl', 'Less: ECL allowance (Rs Cr)', f='=[AQ!ecl_tot]', kf='=[AQ!ecl_tot]', fmt=NUM0)
da.row('net', 'Net loans (Rs Cr) - feeds the balance sheet', hf='=[BS!loans]', kf='=[BS!loans]', e='=[rec]-[ecl]',
       fmt=NUM0, bold=True)
da.row('rpcard', 'Receivables per card-in-force (Rs)', f='=[rec]/[cif]', kf='=[rec]/[cif]', fmt=NUM0)
da.row('turn', 'Spends / average receivables (x)', f='=[spends]/[avg_rec]', fmt=XR)
da.row('mix_t', 'Receivables mix: transactor (%, year-end)', h=pc([None, None, 41, 46]), e=pc([44.0, 43.0, 43.0, 43.0]),
       fmt=PCT1)
da.row('mix_r', 'Receivables mix: revolver (%)', h=pc([None, None, 24, 22]), e=pc([22.0, 22.0, 21.5, 21.0]), fmt=PCT1)
da.row('mix_e', 'Receivables mix: EMI / term (%)', h=pc([None, None, 35, 32]),
       e='=1-[mix_t]-[mix_r]', fmt=PCT1)
da.row('iea', 'Interest-earning receivables (revolver + EMI, %)', hf='=IFERROR(IF([mix_r]="","n.d.",[mix_r]+[mix_e]),"n.d.")',
       e='=[mix_r]+[mix_e]', fmt=PCT1, bold=True)
for c in ['B', 'C']:
    da.pending = [x for x in da.pending if not (x[0] == da.rows['iea'] and x[1] == c)]

da.section('4. Franchise Productivity', years=True, k='FY22A memo')
da.row('emp_n', 'Employees (nos., year-end)', h=[3907, 3829, 4098, 4218], k=3774, e=[4350, 4480, 4600, 4720], fmt=NUM0)
da.row('inc_card', 'Total income per average card (Rs)', f='=[PL!totinc]/[avg_cif]', fmt=NUM0)
da.row('opx_card', 'Operating cost per average card (Rs)', f='=[PL!opex]/[avg_cif]', fmt=NUM0)
da.row('cred_card', 'Credit cost per average card (Rs)', f='=[PL!imp]/[avg_cif]', fmt=NUM0)
da.row('pat_card', 'PAT per average card (Rs)', f='=[PL!pat]/[avg_cif]', fmt=NUM0)
da.row('cif_emp', "Cards-in-force per employee ('000)", f='=[cif]*10000/[emp_n]', fmt=NUM1)
da.row('pat_emp', 'PAT per employee (Rs Cr)', f='=[PL!pat]/[emp_n]', fmt=NUM)

da.section('Assumptions - Franchise Drivers (FY27E-30E)', years=True)
da.row('g_rpc', 'Growth in retail spend per average card (%)', hf='=IFERROR([rpc]/[rpc@p]-1,"n/m")',
       e=pc([5.8, 5.0, 4.8, 4.5]), fmt=PCT)
da.pending = [x for x in da.pending if not (x[0] == da.rows['g_rpc'] and x[1] == 'B')]
da.row('g_corp', 'Corporate spend growth (%)', hf=G('sp_corp'), e=pc([-6.0, 10.0, 10.0, 10.0]), fmt=PCT)
da.row('g_rec', 'Gross receivables growth (%)', hf=G('rec'), e=pc([9.0, 13.0, 13.5, 13.5]), fmt=PCT)
da.note('New accounts: management intends to keep a run-rate above 10 lakh a quarter (Q1FY27 10.23 lakh, Q2FY27 11.06 '
        'lakh; H1 21.29 lakh), so FY27E is 43.8 lakh. Attrition ran 16% / 14% / 12% / 11% in FY23-26 and about 9% '
        'annualised in H1FY27. Retail spends: management guides mid-to-high-teens growth for FY27, but H1 grew only 10% '
        '(the festive season moved into Q3), so the model takes ~14.5%, which already needs about 19% in H2. Corporate spends are kept below 20% of spends and were deliberately cut in Q2FY27 (Rs '
        '15,390 Cr), hence a small FY27E decline. Receivables: no FY27 number guided - management expects growth to resume '
        'in H2 (festive spends and EMI conversion); H1FY27 was +2.5% on March, so 9% is a house estimate. SBI-channel share: '
        'accounts were re-tagged in Q2FY27 (Sep-26 SBI 46% / open market 54%), so earlier shares are not comparable.')

###############################################################################
# Segment Profile
###############################################################################
sp = Sheet('SP', 'REVENUE, YIELD, FEE & FUNDING PROFILE (ONE Ind AS 108 segment - credit cards)')
sp.note('SBI Card reports a single segment. In place of a segment P&L this tab carries the revenue composition, the card '
        'portfolio profile and the three live builds that drive the P&L: yield on receivables (interest on loans), fee '
        'income (cards and spends) and a three-instrument cost of funds (finance costs).')
sp.header(k='FY22A memo')
sp.section('1. Revenue Composition (% of total income)')
for key, lab, src in [('rc_int', 'Interest on card receivables', 'int_loans'),
                      ('rc_inv', 'Interest on investments & deposits', 'int_inv'),
                      ('rc_ic', 'Interchange (spend-based) fees', 'f_ic'),
                      ('rc_inst', 'Instance-based fees (late, over-limit, cash, other)', 'f_inst'),
                      ('rc_mem', 'Membership (subscription) fees', 'f_mem'),
                      ('rc_bdi', 'Business development incentive income', 'bdi'),
                      ('rc_oth', 'Sale of services & insurance commission', None),
                      ('rc_rec', 'Bad debts recovered', 'recov'),
                      ('rc_misc', 'Other income', 'oi_misc')]:
    f = f'=[PL!{src}]/[PL!totinc]' if src else '=([PL!sos]+[PL!ins])/[PL!totinc]'
    sp.row(key, lab, f=f, kf=f, fmt=PCT1)
sp.row('rc_chk', 'Check: composition sums to 100%',
       f='=[rc_int]+[rc_inv]+[rc_ic]+[rc_inst]+[rc_mem]+[rc_bdi]+[rc_oth]+[rc_rec]+[rc_misc]',
       kf='=[rc_int]+[rc_inv]+[rc_ic]+[rc_inst]+[rc_mem]+[rc_bdi]+[rc_oth]+[rc_rec]+[rc_misc]', fmt=PCT1)

sp.section('2. Yield Build (drives PL interest on receivables)', years=True, k='FY22A memo')
sp.row('y_rev', 'Indicative effective yield on revolver balances (%) - house estimate', h=pc([None, None, 43.0, 43.0]),
       e=pc([43.0, 43.0, 43.0, 43.0]), fmt=PCT)
sp.row('y_emi', 'Indicative yield on EMI / term balances (%) - house estimate', h=pc([None, None, 17.5, 17.5]),
       e=pc([18.0, 18.4, 18.4, 18.4]), fmt=PCT)
sp.row('mix_y', 'Mix-weighted indicative yield on gross receivables (%)  [FY25A on closing mix]', fmt=PCT)
sp.put(sp.rows['mix_y'], 'D', '=[DA!mix_r]*[y_rev]+[DA!mix_e]*[y_emi]', PCT)
for c in ['E'] + E:
    sp.put(sp.rows['mix_y'], c, f'={avg("mix_r", "DA")}*[y_rev]+{avg("mix_e", "DA")}*[y_emi]', PCT)
sp.row('calib', 'Realisation factor: book yield / indicative yield (x)', fmt='0.000"x"',
       e=[1.052, 1.042, 1.040, 1.038])
for c in ['D', 'E']:
    sp.put(sp.rows['calib'], c, '=[yld]/[mix_y]', '0.000"x"')
sp.row('yld', 'Yield on average gross receivables (%) - implied (A) / mix x factor (E)',
       hf='=[PL!int_loans]/[DA!avg_rec]', e='=[mix_y]*[calib]', fmt=PCT, bold=True, shade=True)
sp.row('yld_rep', 'Memo: portfolio yield as reported (monthly-average basis)', h=pc([16.7, 16.7, 16.7, 16.5]), k=pc(17.6),
       fmt=PCT)
sp.row('m_int', 'Model interest on card receivables (Rs Cr)', f='=[yld]*[DA!avg_rec]', bold=True)
sp.row('m_ratio', 'Memo: model / audited interest on receivables', hf='=[m_int]/[PL!int_loans]', fmt=PCT)
sp.row('treas_base', 'Treasury base: opening cash, bank balances & investments (Rs Cr)', f='=[BS!cash@p]+[BS!inv@p]')
sp.row('treas_y', 'Yield on treasury base (%)', hf='=[PL!int_inv]/[treas_base]', e=pc([5.60, 5.90, 5.90, 5.80]), fmt=PCT)
sp.row('treas_inc', 'Investment & deposit interest (Rs Cr)', hf='=[PL!int_inv]', e='=[treas_y]*[treas_base]')
sp.row('chk_int', 'Check: model interest income - PL total (must = 0)', f='=ROUND([m_int]+[treas_inc]-[PL!int_tot],1)')
sp.note('Company yield: 17.0% / 16.5% / 16.3% / 16.2% in Q1-Q4FY26 and 16.0% / 16.1% in Q1-Q2FY27 (H1 16.0%). The model '
        'works on a two-point average (FY26A 16.8%, about 30 bps above the company basis). FY27E ~16.2% on that basis: '
        'point-of-sale EMI rates have been raised to ~17% from ~16% over nine months and management expects to pass '
        'higher funding cost on to the incremental EMI book. Revolver / EMI component yields are house estimates, not '
        'company disclosures; the realisation factor ties them to the book yield.')

sp.section('3. Fee & Income Build (drives PL fee lines)', years=True, k='FY22A memo')
sp.row('ic_rate', 'Interchange fees, % of total spends', hf='=[PL!f_ic]/[DA!spends]', kf='=[PL!f_ic]/[DA!spends]',
       e=pc([1.270, 1.265, 1.255, 1.245]), fmt=PCT3)
sp.row('inst_pc', 'Instance-based fees per average card (Rs)', hf='=[PL!f_inst]/[DA!avg_cif]', e=[1165, 1160, 1160, 1160],
       fmt=NUM0)
sp.row('mem_pc', 'Membership fees per average card (Rs)', hf='=[PL!f_mem]/[DA!avg_cif]', e=[545, 545, 550, 555], fmt=NUM0)
sp.row('bdi_rate', 'Business development incentive income, % of total spends', hf='=[PL!bdi]/[DA!spends]',
       kf='=[PL!bdi]/[DA!spends]', e=pc([0.172, 0.172, 0.170, 0.168]), fmt=PCT3)
sp.row('a_sos', 'Sale of services (Rs Cr)', hf='=[PL!sos]', e=[35.0, 35.0, 38.0, 40.0])
sp.row('a_ins', 'Insurance commission income (Rs Cr)', hf='=[PL!ins]', e=[3.0, 3.0, 3.0, 3.0])
sp.row('recov_rate', 'Bad-debt recoveries, % of average receivables', hf='=[PL!recov]/[DA!avg_rec]',
       e=pc([1.10, 1.08, 1.05, 1.05]), fmt=PCT)
sp.row('a_misc', 'Other miscellaneous income (Rs Cr)', hf='=[PL!oi_misc]', e=[20.0, 25.0, 28.0, 30.0])
sp.row('fx_rate', 'Fee & commission EXPENSE (partner payouts, incentives), % of corporate spends',
       hf='=[PL!fee_exp]/[DA!sp_corp]', kf='=[PL!fee_exp]/[DA!sp_corp]', e=pc([1.80, 1.78, 1.76, 1.75]), fmt=PCT)
sp.row('fee_net', 'Memo: fees & other revenue net of fee expense (Rs Cr)',
       f='=[PL!fees]+[PL!bdi]+[PL!sos]+[PL!ins]-[PL!fee_exp]')
sp.row('fee_yld', 'Memo: net fee & other revenue / average receivables (%)', f='=[fee_net]/[DA!avg_rec]', fmt=PCT)
sp.note('Calibration: the Q2FY27 revenue-mix chart implies spend-based fees of 1.23% / 1.35% of spends in Q1 / Q2FY27 '
        '(~1.29% in H1 against 1.19% in FY26A); management expects the network interchange-rate increase to be sustained '
        '"within a range", so FY27E is 1.27% with slight fade. Instance-based fees are guided to grow with cards-in-force '
        '(H1 run-rate about Rs 1,120 per card, festive H2 higher). Recoveries were Rs 316 Cr in H1FY27 (1.09% '
        'annualised).')

sp.section('4. Cost of Funds Build (drives PL finance costs)', years=True, k='FY22A memo')
sp.row('b_bank', 'Bank borrowings: working-capital & term loans, year-end (Rs Cr)', f='=[BS!bor]', kf='=[BS!bor]')
sp.row('b_ds', 'Debt securities: NCDs & CP, year-end', f='=[BS!ds]', kf='=[BS!ds]')
sp.row('b_sub', 'Subordinated debt, year-end', f='=[BS!sub]', kf='=[BS!sub]')
sp.row('b_tot', 'Total borrowings', f='=[b_bank]+[b_ds]+[b_sub]', kf='=[b_bank]+[b_ds]+[b_sub]', bold=True)
sp.row('r_bank', 'Cost of bank borrowings (%, on average)', hf=f'=[i_bank]/{avg("b_bank")}',
       e=pc([6.68, 7.05, 7.12, 7.08]), fmt=PCT)
sp.row('r_ds', 'Cost of debt securities (%, on average)', hf=f'=[i_ds]/{avg("b_ds")}', e=pc([7.55, 7.75, 7.80, 7.75]),
       fmt=PCT)
sp.row('r_sub', 'Cost of subordinated debt (%, on average)', hf=f'=[i_sub]/{avg("b_sub")}',
       e=pc([8.20, 8.20, 8.20, 8.15]), fmt=PCT)
sp.row('r_misc', 'Lease interest & hedging cost, % of average borrowings', hf=f'=[i_misc]/{avg("b_tot")}',
       e=pc([0.04, 0.04, 0.04, 0.04]), fmt=PCT3)
sp.row('i_bank', 'Interest on bank borrowings (Rs Cr)', h=[1036.27, 2042.67, 2621.31, 2509.71], k=510.09,
       e=f'=[r_bank]*{avg("b_bank")}')
sp.row('i_ds', 'Interest on debt securities (Rs Cr)', h=[473.60, 430.12, 297.48, 261.08], k=386.47,
       e=f'=[r_ds]*{avg("b_ds")}')
sp.row('i_sub', 'Interest on subordinated liabilities (Rs Cr)', h=[107.14, 81.47, 238.44, 283.86], k=106.90,
       e=f'=[r_sub]*{avg("b_sub")}')
sp.row('i_misc', 'Lease interest & cost of hedging (Rs Cr)', h=[30.62, 40.96, 21.17, 16.93], k=23.86,
       e=f'=[r_misc]*{avg("b_tot")}')
sp.row('m_fc', 'Model finance costs (Rs Cr)', f='=[i_bank]+[i_ds]+[i_sub]+[i_misc]', kf='=[i_bank]+[i_ds]+[i_sub]+[i_misc]',
       bold=True)
sp.row('fc_ratio', 'Memo: model / audited finance costs', hf='=[m_fc]/[PL!fc]', fmt=PCT)
sp.row('cof', 'Blended cost of funds (%, finance costs / average borrowings)', f=f'=[m_fc]/{avg("b_tot")}', fmt=PCT,
       bold=True)
sp.row('cof_rep', 'Memo: cost of funds as reported', h=pc([6.0, 7.2, 7.4, 6.7]), k=pc(5.2), fmt=PCT)
sp.row('spread_m', 'Model spread: receivables yield - cost of funds (%)', f='=[yld]-[cof]', fmt=PCT, bold=True)
sp.row('nim_m', 'NIM (interest on receivables - finance cost) / avg receivables',
       f='=([PL!int_loans]-[PL!fc])/[DA!avg_rec]', fmt=PCT, bold=True, shade=True)
sp.row('nim_rep', 'Memo: NIM as reported', h=pc([12.1, 11.1, 10.8, 11.2]), k=pc(13.9), fmt=PCT)
sp.note('Daily weighted-average cost of funds 7.3% / 6.8% / 6.7% / 6.6% in Q1-Q4FY26, 6.6% / 6.8% in Q1-Q2FY27 '
        '(+18 bps QoQ). Management expects at least a further 50 bps of repo-rate increase and notes T-bill rates have also '
        'risen, with a 60-75 day repricing lag; NIM guided "range-bound". The model carries ~6.85% blended in FY27E '
        '(H1 6.6%) and ~7.2% in FY28E-29E. FY24A figures use the restated ratios in the FY25 annual report.')

sp.section('5. Borrowing Composition at Year-end (Rs Cr)', years=True, k='FY22A memo')
sp.row('bc_wc', 'Working-capital loans from banks (incl. FCY)', h=[20393.25, 26793.64, 29974.35, 27107.68], k=14180.15)
sp.row('bc_tl', 'Term loans from banks (unsecured)', h=[2749.62, 5199.57, 8488.96, 10512.86], k=499.95)
sp.row('bc_cp', 'Commercial paper', h=[0, 0, 0, 0], k=815.16)
sp.row('bc_ncd', 'Non-convertible debentures (senior)', h=[6606.21, 5988.17, 2998.39, 2957.59], k=6291.18)
sp.row('bc_sub', 'Subordinated debentures (Tier II)', h=[1360.54, 1909.70, 3484.91, 3485.60], k=1196.02)
sp.row('bc_tot', 'Total', hf='=SUM_PLACEHOLDER', fmt=NUM, bold=True)
r_ = sp.rows['bc_tot']
sp.pending = [x for x in sp.pending if x[0] != r_]
for c in H + ['K']:
    sp.put(r_, c, '=[bc_wc]+[bc_tl]+[bc_cp]+[bc_ncd]+[bc_sub]', NUM, True)
sp.row('bc_chk', 'Check: composition - balance-sheet borrowings (rounding only)', hf='=ROUND([bc_tot]-[BS!borr_tot],0)',
       kf='=ROUND([bc_tot]-[BS!borr_tot],0)')
sp.row('bc_short', 'Share of working-capital loans & CP (%)', hf='=([bc_wc]+[bc_cp])/[bc_tot]',
       kf='=([bc_wc]+[bc_cp])/[bc_tot]', fmt=PCT1)
sp.note('Ratings: CRISIL and ICRA AAA/Stable (long term), A1+ (short term), unchanged for ten years. State Bank of India '
        'is the largest lender (working-capital lines Rs 19,876 Cr at Mar-26).')

sp.section('6. Card Portfolio Profile (investor presentations, %)')
sp.header(['New accts Q4FY26', 'Cards Mar-26', 'New accts Q2FY27', 'Cards Sep-26', '30+ dpd index Sep-26'],
          ['B', 'C', 'D', 'E', 'F'], first='Cohort')
for i, (lab, v) in enumerate([
        ('Sourced through SBI (banca)', [46, 36, 49, 46, 0.79]),
        ('Sourced through open market', [54, 64, 51, 54, 1.11]),
        ('Salaried: Government / PSU', [41, 34, 36, 34, 0.53]),
        ('Salaried: Category A', [20, 24, 19, 24, 1.05]),
        ('Salaried: Category B', [39, 42, 45, 42, 1.07]),
        ('Age under 30', [30, 19, 32, 19, 1.15]),
        ('Age 31-45', [50, 55, 47, 54, 1.05]),
        ('Age above 45', [20, 26, 20, 27, 0.78]),
        ('City tier 1', [30, 34, 29, 34, 0.97]),
        ('City tier 2', [20, 21, 20, 21, 1.00]),
        ('City tier 3', [30, 27, 30, 27, 1.05]),
        ('Other towns', [20, 18, 21, 18, 0.99])]):
    r = sp.row(f'pp{i}', lab)
    for c, x in zip(['B', 'C', 'D', 'E'], v[:4]):
        sp.put(r, c, pc(x), PCT1)
    sp.put(r, 'F', v[4], NUM)
sp.note('Salaried split is among salaried cardholders. The 30+ delinquency index is relative to the portfolio (1.00 = '
        'average). The Mar-26 to Sep-26 jump in the SBI share reflects a re-classification of account tags (about 10% of '
        'the portfolio), per management on the Q2FY27 call.')

###############################################################################
# PL
###############################################################################
pl = Sheet('PL', 'PROFIT & LOSS ACCOUNT - IND-AS (Rs Cr)')
pl.note('Audited Ind-AS (the company has no subsidiary), Rs crore as reported. FY26A and FY25A from AR2026; FY24A from '
        'AR2025 / AR2024; FY23A from AR2024 (restated comparative: collection charges Rs 262.18 Cr and professional fees '
        'Rs 221.30 Cr); FY22A memo (col K) from AR2023. Revenue and expense lines are hard-coded audited figures; '
        'subtotals are formulas and tie to reported total income, PBT and PAT (memo / check rows).')
pl.header(k='FY22A memo')
pl.section('1. Revenue from Operations')
pl.row('int_loans', 'Interest on card receivables', h=[6050.17, 7744.72, 9070.42, 9486.10], k=4821.20, e='=[SP!m_int]')
pl.row('int_inv', 'Interest on investments & bank deposits', h=[102.80, 182.40, 276.89, 415.03], k=44.83,
       e='=[SP!treas_inc]')
pl.row('int_tot', 'Total interest income', f='=[int_loans]+[int_inv]', kf='=[int_loans]+[int_inv]', bold=True)
pl.row('int_g', 'Interest income growth (%, YoY)', f=G('int_tot'), fmt=PCT)
pl.row('f_ic', '  Interchange (spend-based) fees', h=[3557.79, 4294.16, 3915.65, 5110.88], k=2557.89,
       e='=[SP!ic_rate]*[DA!spends]')
pl.row('f_inst', '  Instance-based fees (fee-based income)', h=[2075.84, 2740.26, 2874.26, 2817.46], k=1870.51,
       e='=[SP!inst_pc]*[DA!avg_cif]')
pl.row('f_mem', '  Membership (subscription) fees', h=[970.52, 1130.27, 1212.98, 1237.89], k=798.16,
       e='=[SP!mem_pc]*[DA!avg_cif]')
pl.row('fees', 'Fees & commission income', f='=[f_ic]+[f_inst]+[f_mem]', kf='=[f_ic]+[f_inst]+[f_mem]', bold=True)
pl.row('fees_g', 'Fee & commission income growth (%, YoY)', f=G('fees'), fmt=PCT)
pl.row('bdi', 'Business development incentive income (card networks)', h=[740.30, 709.85, 592.34, 756.67], k=447.61,
       e='=[SP!bdi_rate]*[DA!spends]')
pl.row('sos', 'Sale of services', h=[165.77, 163.61, 126.46, 73.00], k=132.19, e='=[SP!a_sos]')
pl.row('ins', 'Insurance commission income', h=[3.45, 3.15, 3.22, 2.60], k=4.88, e='=[SP!a_ins]')
pl.row('rev_ops', 'Total revenue from operations', f='=[int_tot]+[fees]+[bdi]+[sos]+[ins]',
       kf='=[int_tot]+[fees]+[bdi]+[sos]+[ins]', bold=True, shade=True)
pl.row('rev_g', 'Revenue from operations growth (%, YoY)', f=G('rev_ops'), fmt=PCT)
pl.section('2. Other Income')
pl.row('recov', 'Bad debts recovered', h=[584.96, 491.18, 555.25, 686.40], k=503.05, e='=[SP!recov_rate]*[DA!avg_rec]')
pl.row('oi_misc', 'Other income (write-backs, FX, tax-refund interest, misc.)', h=[34.07, 23.90, 9.68, 121.59],
       k=121.20, e='=[SP!a_misc]')
pl.row('oi', 'Total other income', f='=[recov]+[oi_misc]', kf='=[recov]+[oi_misc]', bold=True)
pl.r += 1
pl.row('totinc', 'Total income', f='=[rev_ops]+[oi]', kf='=[rev_ops]+[oi]', bold=True, shade=True)
pl.row('totinc_g', 'Total income growth (%, YoY)', f=G('totinc'), fmt=PCT)
pl.row('totinc_rep', 'Memo: total income as reported', h=[14285.67, 17483.50, 18637.15, 20707.62], k=11301.52)
pl.row('totinc_chk', 'CHECK: model - reported total income', hf='=ROUND([totinc]-[totinc_rep],1)',
       kf='=ROUND([totinc]-[totinc_rep],1)')

pl.section('3. Finance Costs and Net Total Income', years=True, k='FY22A memo')
pl.row('fc', 'Finance costs', h=[1647.63, 2595.22, 3178.40, 3071.58], k=1027.32, e='=[SP!m_fc]')
pl.row('fc_g', 'Finance costs growth (%, YoY)', f=G('fc'), fmt=PCT)
pl.row('nii', 'Net Interest Income (NII = total interest income - finance costs)', f='=[int_tot]-[fc]',
       kf='=[int_tot]-[fc]', bold=True, shade=True)
pl.row('nii_g', 'NII growth (%, YoY)', f=G('nii'), fmt=PCT)
pl.row('nonint', 'Non-interest income (fees, incentives, services, other income)', f='=[totinc]-[int_tot]',
       kf='=[totinc]-[int_tot]')
pl.row('nonint_g', 'Non-interest income growth (%, YoY)', f=G('nonint'), fmt=PCT)
pl.row('nti', 'Net Total Income (NTI = total income - finance costs)', f='=[nii]+[nonint]', kf='=[nii]+[nonint]',
       bold=True, shade=True)
pl.row('nti_g', 'NTI growth (%, YoY)', f=G('nti'), fmt=PCT)

pl.section('4. Operating Cost (incl. fee & commission expense)', years=True, k='FY22A memo')
pl.row('fee_exp', 'Fees & commission expense (partner payouts, incentives)', h=[1371.50, 1642.14, 633.24, 1212.86],
       k=1022.63, e='=[SP!fx_rate]*[DA!sp_corp]')
pl.row('emp', 'Employee benefits expense', h=[561.89, 569.69, 589.56, 661.01], k=472.71, e='=[emp@p]*(1+[a_emp])')
pl.row('dep', 'Depreciation, amortisation & impairment', h=[163.81, 196.75, 146.82, 136.25], k=148.56, e='=[a_dep]')
OX = [('ox_promo', '  Sales promotion', [2183.20, 2370.46, 2537.89, 2803.71], 1728.22, '=[a_promo]*[DA!sp_ret]'),
      ('ox_reward', '  Reward-points redemption', [901.94, 973.73, 1105.54, 1488.42], 622.63, '=[a_reward]*[DA!sp_ret]'),
      ('ox_surch', '  Surcharge waiver to customers', [73.43, 84.87, 94.51, 105.75], 53.31, '=[a_surch]*[DA!sp_ret]'),
      ('ox_txn', '  Card transaction charges', [636.41, 717.39, 765.13, 977.07], 476.02, '=[a_txn]*[DA!spends]'),
      ('ox_coll', '  Collection charges', [262.18, 360.86, 509.42, 653.45], 271.74, '=[a_coll]*[DA!avg_rec]'),
      ('ox_data', '  Data processing charges', [366.85, 416.83, 477.74, 505.21], 302.72, '=[ox_data@p]*(1+[a_data])'),
      ('ox_vlease', '  Variable lease expenses', [164.28, 207.65, 294.41, 371.90], 134.83,
       '=[ox_vlease@p]*(1+[a_vlease])'),
      ('ox_prof', '  Professional & consulting fees', [221.30, 237.25, 237.29, 276.71], 159.79,
       '=[ox_prof@p]*(1+[a_prof])'),
      ('ox_cards', '  Plastic cards & embossing', [46.66, 63.64, 66.16, 76.71], 44.91, '=[a_cards]*[DA!na]'),
      ('ox_adv', '  Advertisement', [135.85, 146.91, 162.66, 138.99], 122.58, '=[ox_adv@p]*(1+[a_adv])')]
OX_TOT = [5351.22, 5960.48, 6636.94, 7750.34]
OX_TOT_K = 4202.30        # 4,200.49 + FY22 fair-value loss 0.10 + derecognition loss 1.71
for key, lab, h_, k_, e_ in OX:
    pl.row(key, lab, h=h_, k=k_, e=e_)
oth_h = [round(OX_TOT[i] - sum(o[2][i] for o in OX), 2) for i in range(4)]
oth_k = round(OX_TOT_K - sum(o[3] for o in OX), 2)
pl.row('ox_oth', '  All other operating expenses (rent, telecom, travel, taxes, royalty, CSR etc.)', h=oth_h, k=oth_k,
       e='=[ox_oth@p]*(1+[a_othg])')
ox_sum = '=' + '+'.join(f'[{o[0]}]' for o in OX) + '+[ox_oth]'
pl.row('ox', 'Operating & other expenses', f=ox_sum, kf=ox_sum, bold=True)
pl.row('opex', 'Total operating cost', f='=[fee_exp]+[emp]+[dep]+[ox]', kf='=[fee_exp]+[emp]+[dep]+[ox]', bold=True,
       shade=True)
pl.row('opex_g', 'Operating cost growth (%, YoY)', f=G('opex'), fmt=PCT)
pl.row('cti', 'Cost to income (%) = operating cost / NTI', f='=[opex]/[nti]', kf='=[opex]/[nti]', fmt=PCT, bold=True)
pl.row('opx_rec', 'Operating cost / average receivables (%)', f='=[opex]/[DA!avg_rec]', fmt=PCT)
pl.row('opx_sp', 'Operating cost / total spends (%)', f='=[opex]/[DA!spends]', kf='=[opex]/[DA!spends]', fmt=PCT)
pl.r += 1
pl.row('ppop', 'Pre-Provisioning Operating Profit (PPOP / earnings before credit cost)', f='=[nti]-[opex]',
       kf='=[nti]-[opex]', bold=True, shade=True)
pl.row('ppop_g', 'PPOP growth (%, YoY)', f=G('ppop'), fmt=PCT)

pl.section('5. Credit Cost', years=True, k='FY22A memo')
pl.row('imp', 'Impairment on financial instruments (write-offs + ECL movement)', h=[2159.05, 3287.42, 4871.51, 4962.39],
       k=2255.84, e='=[a_gcc]*[DA!avg_rec]')
pl.row('imp_g', 'Credit cost growth (%, YoY)', f=G('imp'), fmt=PCT)
pl.row('gcc', 'Gross credit cost / average receivables (%)', f='=[imp]/[DA!avg_rec]', fmt=PCT, bold=True)
pl.row('ncc', 'Net credit cost after recoveries / average receivables (%)', f='=([imp]-[recov])/[DA!avg_rec]', fmt=PCT)
pl.r += 1
pl.row('pbt', 'Profit Before Tax', f='=[ppop]-[imp]', kf='=[ppop]-[imp]', bold=True, shade=True)
pl.row('pbt_rep', 'Memo: PBT as reported (audited)', h=[3030.57, 3231.80, 2580.68, 2913.19], k=2172.16)
pl.row('pbt_g', 'PBT growth (%, YoY)', f=G('pbt'), fmt=PCT)
pl.section('6. Tax and Profit After Tax', years=True, k='FY22A memo')
pl.row('tax_c', 'Current tax (incl. prior years)', h=[799.29, 931.41, 753.25, 751.83], k=382.88, e='=[a_etr]*[pbt]')
pl.row('tax_d', 'Deferred tax charge / (credit)', h=[-27.19, -107.49, -88.98, -5.35], k=173.14, e=[0, 0, 0, 0])
pl.row('tax', 'Total tax expense', f='=[tax_c]+[tax_d]', kf='=[tax_c]+[tax_d]', bold=True)
pl.row('etr', 'Effective tax rate (%)', f='=[tax]/[pbt]', kf='=[tax]/[pbt]', fmt=PCT)
pl.row('pat', 'Profit After Tax (PAT)', f='=[pbt]-[tax]', kf='=[pbt]-[tax]', bold=True, shade=True)
pl.row('pat_rep', 'Memo: PAT as reported (audited)', h=[2258.47, 2407.88, 1916.41, 2166.71], k=1616.14)
pl.row('pat_chk', 'CHECK: model - reported PAT', hf='=ROUND([pat]-[pat_rep],1)', kf='=ROUND([pat]-[pat_rep],1)')
pl.row('pat_g', 'PAT growth (%, YoY)', f=G('pat'), fmt=PCT, bold=True)
pl.row('oci', 'Other comprehensive income (net of tax)', h=[-2.84, -1.35, 2.41, 7.85], k=10.19, e=[0, 0, 0, 0])
pl.row('tci', 'Total comprehensive income', f='=[pat]+[oci]', kf='=[pat]+[oci]')

pl.section('7. Dividend and Per-Share Data', years=True, k='FY22A memo')
pl.row('dps', 'Dividend per share for the year (Rs, FV Rs 10; interim)', h=[2.5, 2.5, 2.5, 2.5], k=2.5, e='=[a_dps]')
pl.row('div', 'Dividend for the year (Rs Cr, = DPS x year-end shares)', f='=[dps]*[BS!shares]', kf='=[dps]*[BS!shares]')
pl.row('payout', 'Payout ratio (%, of PAT)', f='=[div]/[pat]', kf='=[div]/[pat]', fmt=PCT)
pl.row('wsh', 'Weighted average shares (Cr) - implied (A) / average (E)', hf='=[pat]/[eps_rep]', kf='=[pat]/[eps_rep]',
       e='=' + avg('shares', 'BS'))
pl.row('eps', 'EPS (Rs) - reported basic (A) / PAT / weighted shares (E)', hf='=[eps_rep]', kf='=[eps_rep]',
       e='=[pat]/[wsh]', bold=True, shade=True)
pl.row('eps_rep', 'EPS as reported - basic (Rs)', h=[23.92, 25.39, 20.15, 22.77], k=17.16)

pl.section('Assumptions - P&L Drivers (FY27E-30E)', years=True)
pl.row('a_promo', 'Sales promotion, % of retail spends', hf='=[ox_promo]/[DA!sp_ret]', e=pc([0.775, 0.760, 0.750, 0.745]),
       fmt=PCT3)
pl.row('a_reward', 'Reward-points redemption, % of retail spends', hf='=[ox_reward]/[DA!sp_ret]',
       e=pc([0.430, 0.428, 0.425, 0.425]), fmt=PCT3)
pl.row('a_surch', 'Surcharge waiver, % of retail spends', hf='=[ox_surch]/[DA!sp_ret]', e=pc([0.030] * 4), fmt=PCT3)
pl.row('a_txn', 'Card transaction charges, % of total spends', hf='=[ox_txn]/[DA!spends]',
       e=pc([0.230, 0.229, 0.228, 0.227]), fmt=PCT3)
pl.row('a_coll', 'Collection charges, % of average receivables', hf='=[ox_coll]/[DA!avg_rec]',
       e=pc([1.15, 1.12, 1.10, 1.09]), fmt=PCT)
pl.row('a_cards', 'Plastic cards & embossing, Rs Cr per lakh new accounts', hf='=[ox_cards]/[DA!na]',
       e=[2.05, 2.05, 2.08, 2.10])
pl.row('a_data', 'Data processing charges growth (%)', hf=G('ox_data'), e=pc([8, 12, 12, 12]), fmt=PCT)
pl.row('a_vlease', 'Variable lease expense growth (%)', hf=G('ox_vlease'), e=pc([10, 12, 12, 12]), fmt=PCT)
pl.row('a_prof', 'Professional fees growth (%)', hf=G('ox_prof'), e=pc([8, 10, 10, 10]), fmt=PCT)
pl.row('a_adv', 'Advertisement growth (%)', hf=G('ox_adv'), e=pc([8, 10, 10, 10]), fmt=PCT)
pl.row('a_othg', 'Other operating expenses growth (%)', hf=G('ox_oth'), e=pc([8, 10, 10, 10]), fmt=PCT)
pl.row('a_emp', 'Employee cost growth (%)', hf=G('emp'), e=pc([15, 10, 10, 10]), fmt=PCT)
pl.row('a_dep', 'Depreciation & amortisation (Rs Cr)', hf='=[dep]', e=[130.0, 140.0, 150.0, 160.0])
pl.row('a_gcc', 'Gross credit cost, % of average receivables', hf='=[gcc]', e=pc([6.10, 6.05, 6.00, 6.00]), fmt=PCT)
pl.row('a_etr', 'Effective tax rate (%)', hf='=[etr]', e=pc([25.5, 25.4, 25.4, 25.4]), fmt=PCT)
pl.row('a_dps', 'Dividend per share (Rs)', hf='=[dps]', e=[3.0, 3.0, 3.5, 3.5])
pl.note('Basis (Q2FY27 call, 23-Oct-2026, and H1FY27 actuals: PAT Rs 1,442 Cr, +44% YoY). Cost to income guided at 57-59% '
        'for FY27 (H1 58.7%; Q3 carries festive promotion spend) - the cost lines above produce the upper half of that '
        'band and ease only slightly afterwards. Gross credit cost guided ~6% for FY27 with 5.5-6% seen as the '
        'comfortable range and little room to fall further (H1 6.1% incl. the Rs 100 Cr management overlay build). '
        'FY22A-26A credit costs on the model two-point average differ from the company monthly-average ratios. Employee '
        'cost FY27E includes the Rs 27 Cr Labour-Codes past-service charge booked in Q1FY27. Dividend: Rs 2.50 interim in '
        'each of FY22-26; the higher forecast DPS is a house assumption.')

###############################################################################
# BS
###############################################################################
bs = Sheet('BS', 'BALANCE SHEET (Rs Cr)')
bs.note('Audited Ind-AS. FY26A and FY25A from AR2026; FY24A from AR2025 / AR2024; FY23A from AR2024 / AR2023; FY22A '
        'opening (col K) from AR2023. Every historical column ties to reported Total Assets. FY27E-30E: "Cash & bank '
        'balances" is the balancing item, CHECK row = 0.00.')
bs.header(k='FY22A memo')
bs.section('Liabilities & Equity')
bs.row('esc', 'Equity share capital (FV Rs 10)', h=[946.07, 950.97, 951.36, 951.60], k=943.18, e='=[shares]*[fv_ps]')
bs.row('oth_eq', 'Other equity', h=[8883.99, 11133.06, 12830.36, 14773.90], k=6809.52,
       e='=[oth_eq@p]+[PL!pat]+[PL!oci]-[PL!div]+[a_esop]')
bs.row('nw', 'Net worth', f='=[esc]+[oth_eq]', kf='=[esc]+[oth_eq]', bold=True, shade=True)
bs.row('ds', 'Debt securities (NCDs, commercial paper)', h=[6606.21, 5988.17, 2998.39, 2957.59], k=7106.34,
       e='=[a_ds]*[borr_tot]')
bs.row('bor', 'Borrowings other than debt securities (bank working-capital & term loans)',
       h=[23142.86, 31993.21, 38463.31, 37620.54], k=14680.10, e='=[borr_tot]-[ds]-[sub]')
bs.row('sub', 'Subordinated liabilities', h=[1360.54, 1909.70, 3484.91, 3485.60], k=1196.02, e='=[a_sub]')
bs.row('borr_tot', 'Total borrowings', hf='=[ds]+[bor]+[sub]', kf='=[ds]+[bor]+[sub]', e='=[a_lev]*[loans]', bold=True)
bs.row('pay', 'Trade & other payables', h=[1405.96, 1528.63, 1604.69, 1720.89], k=1127.67, e='=[a_pay]*[DA!rec]')
bs.row('ofl', 'Other financial liabilities (network partners, card-holder credits, lease, derivative)',
       h=[1685.44, 2945.17, 3368.98, 2843.76], k=1572.69, e='=[a_ofl]*[DA!rec]')
bs.row('ofl_np', '    memo: payable to network partners', h=[700.14, 2069.15, 2797.43, 2258.25], k=684.54)
bs.row('ofl_cc', '    memo: excess amount from card-holders', h=[312.08, 317.40, 302.35, 411.75], k=355.12)
bs.row('ofl_ls', '    memo: lease liabilities', h=[421.47, 423.62, 224.07, 166.54], k=302.45)
bs.row('prov', 'Provisions (reward points, employee benefits)', h=[637.99, 635.63, 676.70, 808.01], k=477.39,
       e='=[a_prov]*[DA!sp_ret]')
bs.row('prov_rp', '    memo: provision for reward-points redemption', h=[548.97, 559.99, 595.20, 712.08], k=410.14)
bs.row('onfl', 'Other non-financial liabilities (unamortised membership fees, statutory)',
       h=[876.50, 1086.69, 1167.10, 1165.90], k=735.52, e='=[a_onfl]*[DA!rec]')
bs.row('onfl_mf', '    memo: unamortised membership fees', h=[531.44, 579.17, 607.25, 590.98], k=441.16)
tl_f = '=[nw]+[borr_tot]+[pay]+[ofl]+[prov]+[onfl]'
bs.row('tl', 'Total Liabilities & Equity', f=tl_f, kf=tl_f, bold=True, shade=True)

bs.section('Assets', years=True, k='FY22A memo')
bs.row('loans', 'Loans (card receivables net of ECL)', h=[39360.98, 49078.95, 53934.62, 54984.36], k=30187.25,
       e='=[DA!net]', bold=True)
bs.row('inv', 'Investments (government securities, T-bills, liquid instruments)',
       h=[2139.69, 3519.13, 6235.10, 6373.73], k=1297.19, e='=[a_inv]*[borr_tot]')
bs.row('rec_oth', 'Trade receivables & other financial assets', h=[558.65, 573.11, 513.85, 597.56], k=381.79,
       e='=[a_otha]*[DA!rec]')
bs.row('taxa', 'Tax assets (current and deferred)', h=[252.35, 364.81, 449.78, 473.03], k=259.77, e='=[taxa@p]')
bs.row('dta', '    memo: of which deferred tax assets', h=[246.67, 354.61, 442.78, 446.09], k=218.53, e='=[dta@p]')
bs.row('fa', 'Fixed assets (PPE, CWIP, intangibles, right-of-use)', h=[573.65, 564.41, 330.26, 231.12], k=453.70,
       e='=[fa@p]*(1+[a_fag])')
bs.row('intang', '    memo: intangible assets incl. under development', h=[120.05, 126.00, 103.36, 73.14], k=130.16,
       e='=[a_intang]*[fa]')
bs.row('cac', 'Unamortised card-acquisition cost', h=[1051.31, 1090.96, 1148.60, 1037.65], k=754.72,
       e='=[a_cac]*[DA!na]')
bs.row('onfa', 'Other non-financial assets (GST recoverable, prepaid, advances)', h=[254.46, 250.24, 195.40, 310.56],
       k=207.62, e='=[onfa@p]*(1+[a_onfag])')
bs.row('cash', 'Cash, cash equivalents & other bank balances (balancing item)',
       h=[1354.47, 2729.62, 2738.19, 2319.78], k=1106.39,
       e='=[tl]-[loans]-[inv]-[rec_oth]-[taxa]-[fa]-[cac]-[onfa]')
ta_f = '=[loans]+[inv]+[rec_oth]+[taxa]+[fa]+[cac]+[onfa]+[cash]'
bs.row('ta', 'Total Assets', f=ta_f, kf=ta_f, bold=True, shade=True)
bs.row('ta_g', 'Total asset growth (%, YoY)', f=G('ta'), fmt=PCT)
bs.r += 1
bs.row('ta_rep', 'Memo: reported Total Assets (audited)', h=[45545.56, 58171.23, 65545.80, 66327.79], k=34648.43)
bs.row('chk', 'CHECK: Total Assets - Total Liabilities & Equity (must = 0)', f='=ROUND([ta]-[tl],4)',
       kf='=ROUND([ta]-[tl],4)')
bs.row('chk_rep', 'CHECK: model Total Assets - reported (historical, rounding only)', hf='=ROUND([ta]-[ta_rep],1)',
       kf='=ROUND([ta]-[ta_rep],1)')
bs.row('cash_ta', 'Memo: cash & bank / total assets (%) - liquidity sanity check', f='=[cash]/[ta]', kf='=[cash]/[ta]',
       fmt=PCT)
bs.row('liq_ta', 'Memo: cash, bank & investments / total assets (%)', f='=([cash]+[inv])/[ta]',
       kf='=([cash]+[inv])/[ta]', fmt=PCT)

bs.section('Per-share inputs', years=True, k='FY22A memo')
bs.row('shares', 'Year-end shares (Cr, FV Rs 10)', hf='=[esc]/[fv_ps]', kf='=[esc]/[fv_ps]', e='=[shares@p]+[a_shr]')
bs.row('bvps', 'Book value per share (Rs)', f='=[nw]/[shares]', kf='=[nw]/[shares]', bold=True)

bs.section('Assumptions - Balance Sheet Drivers (FY27E-30E)', years=True)
bs.row('a_lev', 'Total borrowings / net loans (x)', hf='=[borr_tot]/[loans]', e=[0.790, 0.767, 0.751, 0.739],
       fmt='0.000"x"')
bs.row('a_ds', 'Debt securities, % of total borrowings', hf='=[ds]/[borr_tot]', e=pc([6.5, 7.0, 7.5, 8.0]), fmt=PCT)
bs.row('a_sub', 'Subordinated liabilities (Rs Cr, incl. accrued interest)', hf='=[sub]', e=[3480.0, 3485.0, 4235.0, 4135.0])
bs.row('a_pay', 'Trade & other payables, % of receivables', hf='=[pay]/[DA!rec]', e=pc([3.00] * 4), fmt=PCT)
bs.row('a_ofl', 'Other financial liabilities, % of receivables', hf='=[ofl]/[DA!rec]', e=pc([4.80] * 4), fmt=PCT)
bs.row('a_prov', 'Provisions, % of retail spends', hf='=[prov]/[DA!sp_ret]', e=pc([0.225, 0.220, 0.220, 0.220]), fmt=PCT3)
bs.row('a_onfl', 'Other non-financial liabilities, % of receivables', hf='=[onfl]/[DA!rec]',
       e=pc([2.00, 1.98, 1.96, 1.95]), fmt=PCT)
bs.row('a_inv', 'Investments, % of total borrowings (liquidity buffer)', hf='=[inv]/[borr_tot]', e=pc([14.5] * 4), fmt=PCT)
bs.row('a_otha', 'Trade receivables & other financial assets, % of receivables', hf='=[rec_oth]/[DA!rec]',
       e=pc([1.05] * 4), fmt=PCT)
bs.row('a_fag', 'Fixed assets growth (%)', hf=G('fa'), e=pc([4, 6, 6, 6]), fmt=PCT)
bs.row('a_intang', 'Intangibles, % of fixed assets', hf='=[intang]/[fa]', e=pc([31.0] * 4), fmt=PCT)
bs.row('a_cac', 'Card-acquisition cost carried, Rs Cr per lakh new accounts', hf='=[cac]/[DA!na]', e=[27.0] * 4)
bs.row('a_onfag', 'Other non-financial assets growth (%)', hf=G('onfa'), e=pc([5, 10, 10, 10]), fmt=PCT)
bs.row('a_esop', 'ESOP charge + exercise premium credited to equity (Rs Cr)', e=[8.0, 8.0, 8.0, 8.0])
bs.row('a_shr', 'Shares issued on ESOP exercise (Cr shares)', e=[0.02, 0.02, 0.02, 0.02], fmt='0.000')
bs.row('fv_ps', 'Face value per share (Rs)', h=[10, 10, 10, 10], k=10, e=[10, 10, 10, 10], fmt=NUM0)
bs.note('No equity raise is modelled: CRAR was 26.5% at Sep-26. Borrowings / net loans (0.80x Mar-26, 0.85x Sep-26) '
        'steps down as retained earnings fund more of the book, keeping the balancing cash line near its historical share '
        'of assets. Subordinated debt: Rs 250 Cr matures Jan-29 and Rs 100 Cr Jun-29; a Rs 1,000 Cr fresh issue in FY29E '
        'is a house assumption.')

###############################################################################
# Asset Quality
###############################################################################
aq = Sheet('AQ', 'ASSET QUALITY & PROVISIONING (Rs Cr)')
aq.note('Stage-wise gross carrying amount and ECL from the credit-risk notes of the annual reports. Stage 3 = 90-179 dpd '
        'plus settled, restructured, deceased and linked accounts (written off beyond 180 dpd). Net NPA % = (Stage 3 - '
        'Stage-3 ECL) / (receivables - Stage-3 ECL), the company definition. FY27E-30E: GNPA %, Stage-3 coverage, total ECL '
        'cover and Stage-2 share are inputs.')
aq.header(k='FY22A memo')
aq.section('1. GNPA / NNPA / Coverage')
aq.row('gross', 'Gross card receivables', hf='=[s1g]+[s2g]+[s3g]', kf='=[s1g]+[s2g]+[s3g]', e='=[DA!rec]', bold=True)
aq.row('gnpa_p', 'Gross Stage 3 / GNPA (%)', hf='=[gnpa]/[gross]', kf='=[gnpa]/[gross]', e=pc([1.95, 2.00, 2.05, 2.05]),
       fmt=PCT, bold=True, shade=True)
aq.row('gnpa', 'Gross Stage 3 / GNPA (Rs Cr)', hf='=[s3g]', kf='=[s3g]', e='=[gnpa_p]*[gross]')
aq.row('pcr', 'Stage-3 provision coverage (PCR, %)', hf='=[ecl3]/[gnpa]', kf='=[ecl3]/[gnpa]',
       e=pc([59.5, 59.0, 58.5, 58.5]), fmt=PCT)
aq.row('ecl3', 'Stage-3 ECL (Rs Cr)', hf='=[s3p]', kf='=[s3p]', e='=[pcr]*[gnpa]')
aq.row('nnpa', 'Net Stage 3 / NNPA (Rs Cr)', f='=[gnpa]-[ecl3]', kf='=[gnpa]-[ecl3]')
aq.row('nnpa_p', 'NNPA (%)', f='=[nnpa]/([gross]-[ecl3])', kf='=[nnpa]/([gross]-[ecl3])', fmt=PCT, bold=True)
aq.row('ecl_cov', 'Total ECL / gross receivables (%)', hf='=[ecl_tot]/[gross]', kf='=[ecl_tot]/[gross]',
       e=pc([3.10, 3.07, 3.07, 3.07]), fmt=PCT)
aq.row('ecl_tot', 'Total ECL allowance on receivables (Rs Cr)', hf='=[s1p]+[s2p]+[s3p]', kf='=[s1p]+[s2p]+[s3p]',
       e='=[ecl_cov]*[gross]')
aq.row('overlay', '    memo: management overlay within ECL (Rs Cr; FY24A-25A not disclosed)', h=[0, None, None, 220],
       k=50.56)
aq.row('nnpa_nw', 'Net Stage 3 / Net worth (%)', f='=[nnpa]/[BS!nw]', kf='=[nnpa]/[BS!nw]', fmt=PCT)
aq.row('gnpa_rep', 'Memo: GNPA % as reported', h=pc([2.35, 2.76, 3.08, 2.41]), k=pc(2.22), fmt=PCT)
aq.row('nnpa_rep', 'Memo: NNPA % as reported', h=pc([0.87, 0.99, 1.46, 1.04]), k=pc(0.78), fmt=PCT)

aq.section('2. Credit Cost, Write-offs & Recoveries', years=True, k='FY22A memo')
aq.row('cc_amt', 'Impairment charge (P&L)', f='=[PL!imp]', kf='=[PL!imp]')
aq.row('wo', '  Gross bad debts written off', h=[1888.85, 2880.54, 4732.47, 4925.77], k=2811.26,
       e='=[cc_amt]-[prov_chg]')
aq.row('prov_chg', '  ECL build / (release) incl. other financial assets', hf='=[cc_amt]-[wo]', kf='=[cc_amt]-[wo]',
       e='=[ecl_tot]-[ecl_tot@p]')
aq.row('rcv', 'Bad debts recovered (in other income)', f='=[PL!recov]', kf='=[PL!recov]')
aq.row('ncc_amt', 'Net credit cost (impairment - recoveries)', f='=[cc_amt]-[rcv]', kf='=[cc_amt]-[rcv]', bold=True)
aq.row('cc_g', 'Gross credit cost / average receivables (%)', f='=[PL!gcc]', fmt=PCT, bold=True)
aq.row('cc_n', 'Net credit cost / average receivables (%)', f='=[PL!ncc]', fmt=PCT)
aq.row('wo_r', 'Write-offs / average receivables (%)', f='=[wo]/[DA!avg_rec]', fmt=PCT)
aq.row('gcc_rep', 'Memo: gross credit cost as reported', h=pc([5.9, 7.1, 9.0, 8.6]), k=pc(8.3), fmt=PCT1)
aq.row('ncc_rep', 'Memo: net credit cost as reported', h=pc([4.3, 6.0, 7.9, 7.4]), k=pc(6.4), fmt=PCT1)

aq.section('3. Ind-AS Stage 1 / 2 / 3 (gross carrying and ECL, Rs Cr)', years=True, k='FY22A memo')
aq.row('s1g', 'Stage 1 - gross', h=[37546.64, 46539.14, 51321.09, 53466.28], k=27931.49, e='=[gross]-[s2g]-[s3g]')
aq.row('s2g', 'Stage 2 - gross', h=[2217.45, 2902.22, 2801.21, 2089.85], k=2656.46, e='=[a_s2]*[gross]')
aq.row('s3g', 'Stage 3 - gross', h=[957.53, 1404.23, 1718.00, 1370.10], k=693.42, e='=[gnpa]')
aq.row('s1p', 'Stage 1 - ECL', h=[647.39, 727.96, 448.91, 687.99], k=455.91, e='=[ecl_tot]-[s2p]-[s3p]')
aq.row('s2p', 'Stage 2 - ECL', h=[104.41, 127.43, 538.32, 464.95], k=185.69, e='=[s2c]*[s2g]')
aq.row('s3p', 'Stage 3 - ECL', h=[608.83, 911.25, 918.45, 788.93], k=452.52, e='=[ecl3]')
aq.row('s1s', 'Stage 1 share of receivables (%)', f='=[s1g]/[gross]', kf='=[s1g]/[gross]', fmt=PCT)
aq.row('s2s', 'Stage 2 share of receivables (%)', f='=[s2g]/[gross]', kf='=[s2g]/[gross]', fmt=PCT)
aq.row('s1c', 'Stage 1 coverage (%)', f='=[s1p]/[s1g]', kf='=[s1p]/[s1g]', fmt=PCT)
aq.row('s2c', 'Stage 2 coverage (%)', hf='=[s2p]/[s2g]', kf='=[s2p]/[s2g]', e=pc([22.5, 22.0, 22.0, 22.0]), fmt=PCT)
aq.row('chk_net', 'Check: gross - ECL - balance-sheet loans (rounding only)', hf='=ROUND([gross]-[ecl_tot]-[BS!loans],0)',
       kf='=ROUND([gross]-[ecl_tot]-[BS!loans],0)')
aq.row('a_s2', 'Assumption: Stage-2 share of receivables (%)', hf='=[s2s]', e=pc([3.80, 3.90, 4.00, 4.00]), fmt=PCT)

SEG = [('ru', 'Retail - unsecured'), ('rs', 'Retail - secured'), ('cu', 'Corporate - unsecured'),
       ('cs', 'Corporate - secured')]
GROSS = {'ru': ([37181.80, 46105.44, 50800.26, 52692.07], 27540.46, [2210.73, 2896.74, 2777.50, 2061.38], 2649.79,
                [956.45, 1403.69, 1717.70, 1369.80], 691.56),
         'rs': ([267.02, 257.79, 260.73, 269.65], 291.37, [6.55, 5.45, 4.93, 3.73], 6.47,
                [1.08, 0.55, 0.30, 0.30], 1.86),
         'cu': ([89.19, 165.19, 249.11, 497.95], 59.11, [0, 0, 16.98, 24.74], 0.15, [0, 0, 0, 0], 0),
         'cs': ([8.63, 10.71, 10.99, 6.61], 40.55, [0.17, 0.03, 1.80, 0], 0.05, [0, 0, 0, 0], 0)}
ECLS = {'ru': ([644.32, 723.98, 445.01, 682.70], 452.76, [104.31, 127.36, 537.81, 464.43], 185.58,
               [608.54, 911.12, 918.40, 788.88], 452.01),
        'rs': ([2.07, 1.34, 0.99, 1.13], 2.65, [0.10, 0.07, 0.40, 0.34], 0.11, [0.29, 0.13, 0.05, 0.05], 0.51),
        'cu': ([1.01, 2.63, 2.82, 4.08], 0.50, [0, 0, 0.08, 0.18], 0, [0, 0, 0, 0], 0),
        'cs': ([0, 0, 0.09, 0.08], 0, [0, 0, 0.03, 0], 0, [0, 0, 0, 0], 0)}
aq.section('4. Segment-wise Gross Exposure by Stage (Rs Cr, audited)', years=True, k='FY22A memo')
for code, lab in SEG:
    g = GROSS[code]
    for i, st in enumerate(['1', '2', '3']):
        aq.row(f'g{st}_{code}', f'{lab} - Stage {st}', h=g[2 * i], k=g[2 * i + 1])
    aq.row(f'gt_{code}', f'{lab} - total', hf=f'=[g1_{code}]+[g2_{code}]+[g3_{code}]',
           kf=f'=[g1_{code}]+[g2_{code}]+[g3_{code}]', bold=True)
aq.row('seg_chk', 'Check: segments - stage table (must = 0)',
       hf='=ROUND([gt_ru]+[gt_rs]+[gt_cu]+[gt_cs]-[gross],0)', kf='=ROUND([gt_ru]+[gt_rs]+[gt_cu]+[gt_cs]-[gross],0)')
aq.section('5. Segment-wise ECL and Coverage', years=True, k='FY22A memo')
for code, lab in SEG:
    g = ECLS[code]
    for i, st in enumerate(['1', '2', '3']):
        aq.row(f'p{st}_{code}', f'{lab} - Stage {st} ECL', h=g[2 * i], k=g[2 * i + 1])
for code, lab in SEG:
    for st in ['1', '2', '3']:
        f = f'=IFERROR([p{st}_{code}]/[g{st}_{code}],0)'
        aq.row(f'c{st}_{code}', f'{lab} - Stage {st} coverage (%)', hf=f, kf=f, fmt=PCT)
aq.row('segp_chk', 'Check: segment ECL - total ECL (rounding only)',
       hf='=ROUND(' + '+'.join(f'[p{s}_{c}]' for c, _ in SEG for s in '123') + '-[ecl_tot],0)',
       kf='=ROUND(' + '+'.join(f'[p{s}_{c}]' for c, _ in SEG for s in '123') + '-[ecl_tot],0)')

aq.section('6. Model Inputs for ECL: PD and LGD (company ECL model, year-end)', years=True)
PDLGD = {'ru': ([2.64, 2.17, 1.54, 1.49], [7.14, 6.78, 36.22, 39.13], [63.85, 64.90, 53.46, 57.58]),
         'rs': ([2.78, 2.20, 2.36, 2.49], [5.50, 5.15, 50.17, 53.37], [26.74, 23.71, 16.16, 16.90]),
         'cu': ([1.62, 1.32, 0.88, 0.87], [0.01, 0.00, 0.53, 0.87], [66.64, 70.70, 90.30, 83.64]),
         'cs': ([0.00, 0.00, 0.93, 0.88], [0.00, 0.00, 1.99, 0.88], [0.00, 0.00, 90.30, 83.64])}
for code, lab in SEG:
    p1, p2, lg = PDLGD[code]
    aq.row(f'pd1_{code}', f'{lab} - PD Stage 1 (%)', h=pc(p1), fmt=PCT)
    aq.row(f'pd2_{code}', f'{lab} - PD Stage 2 (%)', h=pc(p2), fmt=PCT)
    aq.row(f'lgd_{code}', f'{lab} - LGD, all stages (%)', h=pc(lg), fmt=PCT)
aq.note('Stage-3 PD is 100%. From FY25A the retail Stage-2 PD is measured over the lifetime, hence the step-up from '
        'single digits. Corporate-secured zero entries in FY23A-24A reflect nil provision.')

aq.section('7. NPA Movement (RBI disclosure, Rs Cr)', years=True, k='FY22A memo')
aq.row('m_open', 'Gross NPA - opening', h=[693.42, 957.53, 1404.23, 1718.00], k=1254.28)
aq.row('m_add', 'Additions (net of repayments)', h=[2152.94, 3327.25, 5046.24, 4577.87], k=2256.43)
aq.row('m_red', 'Reductions (write-offs; FY22A incl. Rs 6.03 Cr derecognised)',
       h=[1888.83, 2880.54, 4732.47, 4925.77], k=2817.29)
aq.row('m_close', 'Gross NPA - closing', hf='=[m_open]+[m_add]-[m_red]', kf='=[m_open]+[m_add]-[m_red]', bold=True)
aq.row('m_chk', 'Check: closing - Stage 3 (rounding only)', hf='=ROUND([m_close]-[s3g],0)', kf='=ROUND([m_close]-[s3g],0)')
aq.row('m_slip', 'Gross additions / opening receivables (%)', hf='=[m_add]/[gross@p]', fmt=PCT)

###############################################################################
# Capital Adequacy
###############################################################################
ca = Sheet('CA', 'CAPITAL ADEQUACY (RBI NBFC prudential norms, Rs Cr)')
ca.note('Tier I, Tier II and ratios are disclosed in the annual reports. The model rebuilds them so that the forecast is '
        'driven by the balance sheet: Tier I = net worth - deferred tax assets - intangibles - unamortised card-acquisition '
        'cost - small residual deductions; Tier II = Stage-1 (standard-asset) provision capped at 1.25% of RWA + discounted '
        'subordinated debt. This reproduces the disclosed Tier II for FY22A-26A. RWA is derived from Tier I / Tier I ratio.')
ca.header(k='FY22A memo')
ca.section('1. Tier I Capital')
ca.row('nw', 'Net worth', f='=[BS!nw]', kf='=[BS!nw]')
ca.row('d_dta', 'Less: deferred tax assets', f='=[BS!dta]', kf='=[BS!dta]')
ca.row('d_int', 'Less: intangible assets (incl. under development)', f='=[BS!intang]', kf='=[BS!intang]')
ca.row('d_cac', 'Less: unamortised card-acquisition cost', f='=[BS!cac]', kf='=[BS!cac]')
ca.row('d_oth', 'Less: other deductions (derived residual; held flat in forecast)',
       hf='=[nw]-[d_dta]-[d_int]-[d_cac]-[t1_rep]', kf='=[nw]-[d_dta]-[d_int]-[d_cac]-[t1_rep]', e='=[d_oth@p]')
ca.row('tier1', 'Tier I capital (all common equity - no perpetual debt)', f='=[nw]-[d_dta]-[d_int]-[d_cac]-[d_oth]',
       kf='=[nw]-[d_dta]-[d_int]-[d_cac]-[d_oth]', bold=True, shade=True)
ca.row('t1_rep', 'Memo: Tier I capital as disclosed', h=[8395.40, 10496.35, 12059.43, 14136.12], k=6633.56)

ca.section('2. Tier II Capital', years=True, k='FY22A memo')
ca.row('sub_face', 'Subordinated debt outstanding (face value)', h=[1300, 1875, 3375, 3375], k=1150,
       e=[3375, 3375, 4125, 4025])
ca.row('sub_q', 'Qualifying subordinated debt (after residual-maturity discount)', h=[600, 1825, 3255, 3185], k=490,
       e=[3115, 2995, 3670, 3065])
ca.row('std', 'Standard-asset (Stage-1) provision, capped at 1.25% of RWA', f='=MIN([AQ!s1p],0.0125*[rwa])',
       kf='=MIN([AQ!s1p],0.0125*[rwa])')
ca.row('tier2', 'Tier II capital', f='=[sub_q]+[std]', kf='=[sub_q]+[std]', bold=True)
ca.row('t2_rep', 'Memo: Tier II capital as disclosed', h=[1115.12, 2552.96, 3703.91, 3872.99], k=884.38)
ca.row('t2_chk', 'CHECK: model - disclosed Tier II (rounding only)', hf='=ROUND([tier2]-[t2_rep],0)',
       kf='=ROUND([tier2]-[t2_rep],0)')

ca.section('3. Risk-Weighted Assets and Ratios', years=True, k='FY22A memo')
ca.row('tc', 'Total capital', f='=[tier1]+[tier2]', kf='=[tier1]+[tier2]', bold=True)
ca.row('rwa', 'Risk-weighted assets', hf='=[t1_rep]/[t1_pct_rep]', kf='=[t1_rep]/[t1_pct_rep]',
       e='=[dens]*[DA!rec]', fmt=NUM0)
ca.row('rwa_g', 'RWA growth (%, YoY)', f=G('rwa'), fmt=PCT)
ca.row('dens', 'RWA density (RWA / gross receivables, x)', hf='=[rwa]/[DA!rec]', kf='=[rwa]/[DA!rec]',
       e=[1.243, 1.243, 1.243, 1.243], fmt='0.000"x"')
ca.row('t1', 'Tier I ratio (%)', f='=[tier1]/[rwa]', kf='=[tier1]/[rwa]', fmt=PCT, bold=True)
ca.row('t2', 'Tier II ratio (%)', f='=[tier2]/[rwa]', kf='=[tier2]/[rwa]', fmt=PCT)
ca.row('crar', 'CRAR (%)', f='=[t1]+[t2]', kf='=[t1]+[t2]', fmt=PCT, bold=True, shade=True)
ca.row('crar_min', 'Regulatory minimum CRAR (%)', f='=0.15', kf='=0.15', fmt=PCT)
ca.row('t1_pct_rep', 'Memo: Tier I ratio as disclosed', h=pc([20.37, 16.51, 17.48, 19.99]), k=pc(21.03), fmt=PCT)
ca.row('crar_rep', 'Memo: CRAR as disclosed', h=pc([23.08, 20.53, 22.85, 25.47]), k=pc(23.83), fmt=PCT)
ca.row('xs', 'Tier I surplus over a 15% internal floor (Rs Cr)', f='=[tier1]-0.15*[rwa]', kf='=[tier1]-0.15*[rwa]', fmt=NUM0)

ca.section('4. Leverage & Capital Generation', years=True, k='FY22A memo')
ca.row('de', 'Debt / equity (x)', f='=[BS!borr_tot]/[BS!nw]', kf='=[BS!borr_tot]/[BS!nw]', fmt=XR)
ca.row('lev', 'Total assets / net worth (x)', f='=[BS!ta]/[BS!nw]', kf='=[BS!ta]/[BS!nw]', fmt=XR)
ca.row('icg', 'Internal capital generation: (PAT - dividend) / opening net worth (%)',
       f='=([PL!pat]-[PL!div])/[BS!nw@p]', fmt=PCT)
ca.note('Nov-2023: RBI raised the risk weight on NBFC credit-card receivables from 100% to 125%, which is why RWA density '
        'stepped from ~1.0x (FY22A-23A) to ~1.25x. Rating AAA/Stable.')

ca.section('5. Q2FY27A Reference (30-Sep-2026)')
ca.header(['Sep-25', 'Mar-26', 'Jun-26', 'Sep-26'], ['B', 'C', 'D', 'E'], first='Ratio')
for key, lab, vals in [('qr_crar', 'CRAR (%)', [22.5, 25.5, 25.6, 26.5]), ('qr_t1', 'Tier I (%)', [17.5, 20.0, 20.3, 21.2])]:
    r = ca.row(key, lab)
    for c, v in zip(['B', 'C', 'D', 'E'], pc(vals)):
        ca.put(r, c, v, PCT1)

###############################################################################
# Ratios (Rs Mn)
###############################################################################
rt = Sheet('RT', 'SBI CARD - RATIO ANALYSIS')
rt.ws['A3'] = 'CMP (Rs)'
rt.ws['A3'].font = F('x', True)
rt.ws['B3'] = EXISTING_CMP if EXISTING_CMP is not None else CMP_DEFAULT
rt.ws['B3'].font = F('input', True)
rt.ws['B3'].fill = PatternFill("solid", fgColor="FFF2CC")
rt.ws['B3'].number_format = NUM
rt.ws['C3'] = 'NSE close, 23-Nov-2026 (manual input - overwrite with a live quote)'
rt.ws['C3'].font = F('note')
rt.r = 4
rt.note('UNITS: all absolute Rs figures on THIS TAB ONLY are in Rs MILLION (Mn) = Rs Crore x 10; every other tab is in '
        'Rs Crore. Per-share figures are in Rs.')
rt.header(k='FY22A memo')


def mn(key, label, src, bold=False, shade=False):
    rt.row(key, label, f=f'=[{src}]*10', kf=f'=[{src}]*10', fmt=NUM0, bold=bold, shade=shade)


rt.section('Profit & Loss (Rs Mn)')
mn('p_int', 'Interest income', 'PL!int_tot')
mn('p_fc', 'Finance costs', 'PL!fc')
mn('p_nii', 'Net interest income', 'PL!nii', True)
mn('p_fees', 'Fees & commission income', 'PL!fees')
rt.row('p_othrev', 'Incentives, services, insurance & other income', f='=([PL!nonint]-[PL!fees])*10',
       kf='=([PL!nonint]-[PL!fees])*10', fmt=NUM0)
mn('p_nti', 'Net total income', 'PL!nti', True)
mn('p_opex', 'Total operating cost (incl. fee expense)', 'PL!opex')
mn('p_ppop', 'Pre-provisioning operating profit', 'PL!ppop', True)
mn('p_imp', 'Impairment / credit cost', 'PL!imp')
mn('p_pbt', 'Profit before tax', 'PL!pbt', True)
mn('p_tax', 'Tax', 'PL!tax')
mn('p_pat', 'Profit after tax', 'PL!pat', True, True)

rt.section('Balance Sheet (Rs Mn)', years=True, k='FY22A memo')
mn('b_esc', 'Equity capital', 'BS!esc')
mn('b_res', 'Reserves & other equity', 'BS!oth_eq')
mn('b_nw', 'Net worth', 'BS!nw', True)
mn('b_bor', 'Total borrowings', 'BS!borr_tot')
rt.row('b_oth', 'Other liabilities & provisions', f='=([BS!tl]-[BS!nw]-[BS!borr_tot])*10',
       kf='=([BS!tl]-[BS!nw]-[BS!borr_tot])*10', fmt=NUM0)
mn('b_tl', 'Total liabilities & equity', 'BS!tl', True)
mn('b_loans', 'Advances (net card receivables)', 'BS!loans')
mn('b_inv', 'Investments', 'BS!inv')
mn('b_cash', 'Cash & bank balances', 'BS!cash')
rt.row('b_otha', 'Fixed & other assets', f='=([BS!ta]-[BS!loans]-[BS!inv]-[BS!cash])*10',
       kf='=([BS!ta]-[BS!loans]-[BS!inv]-[BS!cash])*10', fmt=NUM0)
mn('b_ta', 'Total assets', 'BS!ta', True)

rt.section('Growth Matrix (%, YoY)', years=True)
for key, lab, src in [('gr_nii', 'Net interest income', 'p_nii'), ('gr_fee', 'Fees & commission income', 'p_fees'),
                      ('gr_nti', 'Net total income', 'p_nti'), ('gr_opex', 'Operating cost', 'p_opex'),
                      ('gr_ppop', 'PPOP', 'p_ppop'), ('gr_imp', 'Credit cost', 'p_imp'), ('gr_pat', 'PAT', 'p_pat'),
                      ('gr_nw', 'Net worth', 'b_nw'), ('gr_bor', 'Borrowings', 'b_bor'),
                      ('gr_adv', 'Advances', 'b_loans'), ('gr_ta', 'Total assets', 'b_ta')]:
    rt.row(key, lab, f=G(src), fmt=PCT)
rt.row('gr_sp', 'Total card spends', f='=[DA!sp_g]', fmt=PCT)
rt.row('gr_cif', 'Cards-in-force', f='=[DA!cif_g]', fmt=PCT)
rt.row('gr_rec', 'Gross receivables', f='=[DA!rec_g]', fmt=PCT)

rt.section('Asset Quality', years=True, k='FY22A memo')
for key, lab, src in [('aq_g', 'Gross NPA (%)', 'AQ!gnpa_p'), ('aq_n', 'Net NPA (%)', 'AQ!nnpa_p'),
                      ('aq_pcr', 'Provision coverage, Stage 3 (%)', 'AQ!pcr'),
                      ('aq_ecl', 'Total ECL / receivables (%)', 'AQ!ecl_cov')]:
    rt.row(key, lab, f=f'=[{src}]', kf=f'=[{src}]', fmt=PCT)
rt.row('aq_gcc', 'Gross credit cost / average receivables (%)', f='=[PL!gcc]', fmt=PCT)
rt.row('aq_ncc', 'Net credit cost / average receivables (%)', f='=[PL!ncc]', fmt=PCT)

rt.section('Yields, Costs & Margins - model basis (two-point averages)', years=True)
rt.row('y_yld', 'Yield on average gross receivables (%)', f='=[SP!yld]', fmt=PCT)
rt.row('y_cof', 'Cost of funds (%)', f='=[SP!cof]', fmt=PCT)
rt.row('y_spr', 'Spread (%)', f='=[SP!spread_m]', fmt=PCT)
rt.row('y_nim', 'NIM: (interest on receivables - finance costs) / average receivables', f='=[SP!nim_m]', fmt=PCT, bold=True)
rt.row('y_fee', 'Net fee & other revenue / average receivables (%)', f='=[SP!fee_yld]', fmt=PCT)
rt.row('y_ntia', 'NTI / average total assets (%)', f='=[PL!nti]/' + avg('ta', 'BS'), fmt=PCT)
rt.row('y_cti', 'Cost to income (%)', f='=[PL!cti]', fmt=PCT, bold=True)
rt.row('y_opa', 'Operating cost / average total assets (%)', f='=[PL!opex]/' + avg('ta', 'BS'), fmt=PCT)
rt.row('y_de', 'Debt / equity (x)', f='=[CA!de]', fmt=XR)
rt.row('y_lev', 'Total assets / net worth (x)', f='=[CA!lev]', fmt=XR)

rt.section('Company-reported Ratios (monthly-average basis)', years=True, k='FY22A memo')
for key, lab, h_, k_ in [('co_yld', 'Portfolio yield', [16.7, 16.7, 16.7, 16.5], 17.6),
                         ('co_cof', 'Cost of funds', [6.0, 7.2, 7.4, 6.7], 5.2),
                         ('co_nim', 'Net interest margin', [12.1, 11.1, 10.8, 11.2], 13.9),
                         ('co_cti', 'Cost to income', [58.9, 56.2, 51.8, 55.3], 56.9),
                         ('co_gcc', 'Gross credit cost', [5.9, 7.1, 9.0, 8.6], 8.3),
                         ('co_roaa', 'Return on average assets', [5.6, 4.6, 3.1, 3.2], 5.4),
                         ('co_roae', 'Return on average equity', [25.3, 21.7, 14.6, 14.6], 22.8)]:
    rt.row(key, lab, h=pc(h_), k=pc(k_), fmt=PCT1)

rt.section('Capital Adequacy', years=True, k='FY22A memo')
rt.row('ca_crar', 'CRAR (%)', f='=[CA!crar]', kf='=[CA!crar]', fmt=PCT)
rt.row('ca_t1', 'Tier I (%)', f='=[CA!t1]', kf='=[CA!t1]', fmt=PCT)
rt.row('ca_dens', 'RWA / total assets (x)', f='=[CA!rwa]/[BS!ta]', kf='=[CA!rwa]/[BS!ta]', fmt=XR)

rt.section('Valuation Table', years=True, k='FY22A memo')
mn('v_np', 'Net profit (Rs Mn)', 'PL!pat')
rt.row('v_sh', 'Shares in issue, year-end (Mn, FV Rs 10)', f='=[BS!shares]*10', kf='=[BS!shares]*10', fmt=NUM1)
rt.row('v_eps', 'EPS (Rs)', f='=[PL!eps]', kf='=[PL!eps]', bold=True)
rt.row('v_epsg', 'EPS growth (%)', f=G('v_eps'), fmt=PCT)
rt.row('v_pe', 'P/E at CMP (x)', f='=$B$3/[v_eps]', fmt=XR, bold=True)
rt.row('v_bv', 'Book value per share (Rs)', f='=[BS!bvps]', kf='=[BS!bvps]')
rt.row('v_pbv', 'P/BV at CMP (x)', f='=$B$3/[v_bv]', fmt=XR, bold=True)
rt.row('v_abv', 'Adjusted BVPS (Rs) = (net worth - net Stage 3) / shares', f='=([BS!nw]-[AQ!nnpa])/[BS!shares]',
       kf='=([BS!nw]-[AQ!nnpa])/[BS!shares]')
rt.row('v_pabv', 'P/ABV at CMP (x)', f='=$B$3/[v_abv]', fmt=XR, bold=True)
rt.row('v_roaa', 'RoAA (%) = PAT / average total assets', f='=[PL!pat]/' + avg('ta', 'BS'), fmt=PCT, bold=True, shade=True)
rt.row('v_roae', 'RoAE (%) = PAT / average net worth', f='=[PL!pat]/' + avg('nw', 'BS'), fmt=PCT, bold=True, shade=True)
rt.row('v_dps', 'Dividend per share (Rs)', f='=[PL!dps]', kf='=[PL!dps]')
rt.row('v_dy', 'Dividend yield at CMP (%)', f='=[v_dps]/$B$3', fmt=PCT)
rt.row('v_mcap', 'Market capitalisation at CMP (Rs Mn)', f='=$B$3*[v_sh]', fmt=NUM0)
rt.note('RoAA / RoAE use two-point averages and total net worth; the company uses monthly averages and excludes the '
        'amalgamation capital reserve, so reported ratios (above) differ slightly.')

rt.section('Du Pont Decomposition (% of average total assets)', years=True)
ATA = avg('ta', 'BS')
rt.row('du_int', 'Interest income', f=f'=[PL!int_tot]/{ATA}', fmt=PCT)
rt.row('du_fc', 'Less: finance costs', f=f'=-[PL!fc]/{ATA}', fmt=PCT)
rt.row('du_nii', 'Net interest income', f='=[du_int]+[du_fc]', fmt=PCT, bold=True)
rt.row('du_non', 'Add: fees, incentives & other income', f=f'=[PL!nonint]/{ATA}', fmt=PCT)
rt.row('du_opx', 'Less: operating cost', f=f'=-[PL!opex]/{ATA}', fmt=PCT)
rt.row('du_imp', 'Less: credit cost', f=f'=-[PL!imp]/{ATA}', fmt=PCT)
rt.row('du_pbt', 'PBT margin', f='=[du_nii]+[du_non]+[du_opx]+[du_imp]', fmt=PCT, bold=True)
rt.row('du_tax', 'Less: tax', f=f'=-[PL!tax]/{ATA}', fmt=PCT)
rt.row('du_roaa', 'RoAA', f='=[du_pbt]+[du_tax]', fmt=PCT, bold=True, shade=True)
rt.row('du_lev', 'Leverage: average assets / average equity (x)', f=f'={ATA}/' + avg('nw', 'BS'), fmt=XR)
rt.row('du_roae', 'RoAE = RoAA x leverage', f='=[du_roaa]*[du_lev]', fmt=PCT, bold=True, shade=True)

###############################################################################
# Quarterly
###############################################################################
qt = Sheet('QT', 'QUARTERLY TREND - Q1FY26 to Q2FY27 (Rs Cr unless stated)', width_a=62, col_w=11)
qt.note('Hard-coded from the investor presentations and results (rounded to Rs crore as presented); black = formula. QoQ '
        '= Q2FY27 vs Q1FY27, YoY = Q2FY27 vs Q2FY26; for ratios the change is shown in basis points. Column M is the '
        'Q4FY25 (Mar-25) opening memo used for averages.', to='M')
QCOLS = QC + ['H', 'I', 'J', 'K', 'L', 'M']
QHEAD = QL + ['QoQ', 'YoY', 'H1FY26', 'H1FY27', 'H1 YoY', 'Q4FY25 memo']


def qhdr(first=None):
    qt.header(QHEAD, QCOLS, first=first)


def qsec(text):
    qt.r += 1
    qt.ws[f'A{qt.r}'] = text
    qt.ws[f'A{qt.r}'].font = F('section')
    qt.r += 1


def qrow(key, label, v=None, m=None, f=None, kind='flow', fmt=NUM0, h1=None, bold=False, shade=False, mf=True):
    """kind: flow (H1 = sum) | stock (H1 = period end) | ratio (change in bps; h1 = (a,b) or formula) | none."""
    r = qt.r
    qt.r += 1
    if key:
        qt.rows[key] = r
    qt.ws[f'A{r}'] = label
    qt.ws[f'A{r}'].font = F('x', bold)
    for i, c in enumerate(QC):
        if v is not None and v[i] is not None:
            qt.put(r, c, v[i], fmt, bold)
        elif f is not None:
            qt.put(r, c, f, fmt, bold)
    if m is not None:
        qt.put(r, 'M', m, fmt, bold)
    elif f is not None and mf and '@p' not in f:
        qt.put(r, 'M', f, fmt, bold)
    if kind in ('flow', 'stock'):
        qt.put(r, 'H', f'=IFERROR([{key}@G]/[{key}@F]-1,"n/m")', PCT1)
        qt.put(r, 'I', f'=IFERROR([{key}@G]/[{key}@C]-1,"n/m")', PCT1)
        if kind == 'flow':
            qt.put(r, 'J', f'=[{key}@B]+[{key}@C]', fmt, bold)
            qt.put(r, 'K', f'=[{key}@F]+[{key}@G]', fmt, bold)
        else:
            qt.put(r, 'J', f'=[{key}@C]', fmt, bold)
            qt.put(r, 'K', f'=[{key}@G]', fmt, bold)
        qt.put(r, 'L', f'=IFERROR([{key}@K]/[{key}@J]-1,"n/m")', PCT1)
    elif kind == 'ratio':
        qt.put(r, 'H', f'=IFERROR(([{key}@G]-[{key}@F])*10000,"n/m")', BPS)
        qt.put(r, 'I', f'=IFERROR(([{key}@G]-[{key}@C])*10000,"n/m")', BPS)
        if h1 is not None:
            if isinstance(h1, str):
                qt.put(r, 'J', h1, fmt)
                qt.put(r, 'K', h1, fmt)
            else:
                qt.put(r, 'J', h1[0], fmt)
                qt.put(r, 'K', h1[1], fmt)
            qt.put(r, 'L', f'=IFERROR(([{key}@K]-[{key}@J])*10000,"n/m")', BPS)
    if shade:
        for c in ['A'] + QCOLS:
            qt.ws[f'{c}{r}'].fill = FILL_KEY
    return r


def P(v):
    return pc(v)


qhdr()
qsec('1. INCOME STATEMENT')
qrow('int', 'Interest income', [2493, 2490, 2536, 2382, 2421, 2511], 2415)
qrow('fee', 'Fees & commission income', [2191, 2265, 2367, 2343, 2406, 2434], 2093)
qrow('bdi', 'Business development incentive income', [167, 185, 202, 203, 204, 188], 138)
qrow('sos', 'Sale of services', [26, 20, 21, 6, 10, 7], 27)
qrow('ins', 'Insurance commission income', [0, 0, 2, 1, 1, 1], 1)
qrow('rev', 'Revenue from operations', f='=[int]+[fee]+[bdi]+[sos]+[ins]', bold=True)
qrow('oi', 'Other income (incl. recoveries)', [158, 175, 226, 252, 165, 161], 158)
qrow('ti', 'Total income', f='=[rev]+[oi]', bold=True, shade=True)
qrow('fc', 'Finance costs', [813, 760, 785, 714, 745, 787], 795)
qrow('nti', 'Net total income (total income - finance costs)', f='=[ti]-[fc]', bold=True)
qrow('feex', 'Fees & commission expense', [187, 269, 347, 409, 397, 334], 195)
qrow('emp', 'Employee benefits expense (Q1FY27 incl. Rs 27 Cr Labour-Codes cost)', [161, 158, 184, 158, 207, 181], 154)
qrow('dep', 'Depreciation, amortisation & impairment', [35, 35, 34, 32, 31, 33], -2)
qrow('ox', 'Operating & other expenses', [1739, 2022, 2032, 1961, 1986, 2102], 1725)
qrow('opex', 'Total operating cost', f='=[feex]+[emp]+[dep]+[ox]', bold=True)
qrow('ppop', 'Earnings before credit cost (PPOP)', f='=[nti]-[opex]', bold=True, shade=True)
qrow('imp', 'Impairment on financial instruments', [1352, 1293, 1222, 1097, 948, 819], 1245)
qrow('pbt', 'Profit before tax', f='=[ppop]-[imp]', bold=True)
qrow('pat', 'Profit after tax', [556, 445, 557, 609, 664, 778], 534, bold=True, shade=True)
qrow('tax', 'Tax expense (PBT - PAT)', f='=[pbt]-[pat]')
qrow('pbt_rep', 'Memo: PBT as presented', [748, 600, 749, 816, 893, 1046], 719)
qrow('pbt_chk', 'Check: computed - presented PBT (rounding only)', f='=[pbt]-[pbt_rep]', kind='none')
qrow('eps', 'EPS (Rs, PAT / period-end shares; not annualised)', f='=[pat]/([esc]/10)', fmt=NUM, kind='flow')
qsec('Growth & margin analytics')
qrow('a_cti', 'Cost to income (computed)', f='=[opex]/[nti]', fmt=PCT1, kind='ratio', h1='=[opex]/[nti]')
qrow('a_etr', 'Effective tax rate', f='=[tax]/[pbt]', fmt=PCT1, kind='ratio', h1='=[tax]/[pbt]')
qrow('a_gcc', 'Credit cost / average receivables (annualised, two-point)', f='=[imp]*4/AVERAGE([rec@p],[rec])',
     fmt=PCT1, kind='ratio', h1=('=[imp]*2/AVERAGE([rec@M],[rec@C])', '=[imp]*2/AVERAGE([rec@E],[rec@G])'))
qrow('a_roaa', 'RoAA computed (PAT x4 / average total assets)', f='=[pat]*4/AVERAGE([ta@p],[ta])', fmt=PCT1,
     kind='ratio', h1=('=[pat]*2/AVERAGE([ta@M],[ta@C])', '=[pat]*2/AVERAGE([ta@E],[ta@G])'))
qrow('a_roae', 'RoAE computed (PAT x4 / average net worth)', f='=[pat]*4/AVERAGE([nw@p],[nw])', fmt=PCT1, kind='ratio',
     h1=('=[pat]*2/AVERAGE([nw@M],[nw@C])', '=[pat]*2/AVERAGE([nw@E],[nw@G])'))
qrow('a_other', 'Fees, incentives & other income / total income', f='=([ti]-[int])/[ti]', fmt=PCT1, kind='ratio',
     h1='=([ti]-[int])/[ti]')

qsec('2. REVENUE MIX (investor presentation, % of revenue from operations)')
qhdr('Revenue mix')
qrow('mx_int', 'Interest income', P([51, 50, 49, 48, 48, 49]), P(52), kind='ratio', fmt=PCT1)
qrow('mx_spd', 'Spend-based (interchange) fees', P([24, 26, 27, 28, 29, 29]), P(23), kind='ratio', fmt=PCT1)
qrow('mx_ins', 'Instance-based fees & others', P([19, 18, 17, 18, 17, 16]), P(19), kind='ratio', fmt=PCT1)
qrow('mx_sub', 'Subscription-based fees', P([6, 6, 6, 6, 6, 6]), P(7), kind='ratio', fmt=PCT1)
qrow('spd_amt', 'Implied spend-based fees (Rs Cr, = mix x revenue)', f='=[mx_spd]*[rev]')
qrow('spd_rate', 'Implied spend-based fees / total spends', f='=[spd_amt]/[spends]', fmt=PCT, kind='ratio',
     h1='=[spd_amt]/[spends]')

qsec('3. BUSINESS METRICS')
qhdr('Cards & spends')
qrow('na', 'New accounts (lakh)', [8.73, 9.36, 8.64, 9.17, 10.23, 11.06], 11.09, fmt=NUM)
qrow('cif', 'Cards-in-force (crore)', [2.12, 2.15, 2.18, 2.21, 2.26, 2.32], 2.08, kind='stock', fmt=NUM)
qrow('sp_ret', 'Retail spends', [82404, 89611, 91962, 89786, 94033, 95299], 79709)
qrow('sp_cor', 'Corporate spends', [10840, 17452, 22739, 25564, 24442, 15390], 8656)
qrow('spends', 'Total spends', f='=[sp_ret]+[sp_cor]', bold=True)
qrow('cor_sh', 'Corporate share of spends', f='=[sp_cor]/[spends]', fmt=PCT1, kind='ratio', h1='=[sp_cor]/[spends]')
qrow('spc', "Spend per card, retail + corporate (Rs '000, annualised, reported)", [177, 201, 212, 210, 212, 194], 172,
     kind='stock')
qrow('rpc', "Retail spend per card (Rs '000, reported)", [157, 168, 170, 164, 168, 167], 155, kind='stock')
qrow('act', '30-day retail spend active rate', P([52, 53, 53, 52, 53, 53]), P(51), kind='ratio', fmt=PCT1)
qrow('rec', 'Gross receivables (period-end)', [56607, 59845, 57213, 56926, 58269, 58376], 55840, kind='stock', bold=True,
     shade=True)
qrow('rpcard', 'Receivables per card (Rs)', [26710, 27832, 26233, 25762, 25806, 25203], 26816, kind='stock')
qrow('m_t', 'Mix - transactor', P([40, 44, 44, 46, 45, 45]), P(41), kind='ratio', fmt=PCT1)
qrow('m_r', 'Mix - revolver', P([24, 22, 23, 22, 22, 22]), P(24), kind='ratio', fmt=PCT1)
qrow('m_e', 'Mix - EMI / term', P([36, 34, 34, 32, 33, 33]), P(35), kind='ratio', fmt=PCT1)
qrow('iea', 'Interest-earning receivables (revolver + EMI)', f='=[m_r]+[m_e]', fmt=PCT1, kind='ratio')

qsec('4. COMPANY-REPORTED YIELD, COST OF FUNDS & RETURNS (Q1FY27 onward on four-point averages)')
qhdr('Reported ratio')
for key, lab, v, m, h1 in [
        ('r_yld', 'Portfolio yield', [17.0, 16.5, 16.3, 16.2, 16.0, 16.1], 17.0, (16.7, 16.0)),
        ('r_cof', 'Cost of funds', [7.1, 6.4, 6.5, 6.4, 6.5, 6.6], 7.2, (6.8, 6.6)),
        ('r_dwa', 'Daily weighted-average cost of funds', [7.3, 6.8, 6.7, 6.6, 6.6, 6.8], 7.5, None),
        ('r_nim', 'Net interest margin', [11.2, 11.2, 11.0, 11.1, 10.8, 10.8], 11.2, (11.2, 10.8)),
        ('r_cti', 'Cost to income', [50.3, 56.8, 56.8, 57.2, 58.7, 58.7], 51.4, (53.6, 58.7)),
        ('r_gcc', 'Gross credit cost', [9.6, 9.0, 8.3, 7.7, 6.5, 5.6], 9.0, (9.3, 6.1)),
        ('r_roaa', 'RoAA', [3.4, 2.6, 3.2, 3.6, 3.9, 4.4], 3.4, (3.0, 4.2)),
        ('r_roae', 'RoAE', [15.8, 12.1, 14.7, 15.6, 16.5, 18.4], 15.5, (13.9, 17.5))]:
    qrow(key, lab, P(v), P(m), kind='ratio', fmt=PCT1, h1=tuple(P(list(h1))) if h1 else None)

qsec('5. ASSET QUALITY & ECL')
qhdr('Credit cost (Rs Cr)')
qrow('gcc_amt', 'Gross credit cost on loans', [1352, 1293, 1220, 1098, 948, 816], 1244)
qrow('gwo', '  Gross write-offs', [1280, 1281, 1220, 1145, 1013, 849], 1303)
qrow('pchg', '  Provision build / (release)', [72, 12, 0, -47, -65, -32], -59)
qrow('rcv', 'Recoveries', [157, 170, 170, 189, 157, 159], 154)
qrow('ncc', 'Net credit cost', f='=[gcc_amt]-[rcv]', bold=True)
qrow('s1', 'Stage 1 share', P([92.2, 93.0, 93.2, 93.9, 94.4, 94.4]), P(91.9), kind='ratio', fmt=PCT1)
qrow('s2', 'Stage 2 share', P([4.7, 4.2, 3.9, 3.7, 3.6, 3.7]), P(5.0), kind='ratio', fmt=PCT1)
qrow('gnpa', 'GNPA (Stage 3)', P([3.07, 2.85, 2.86, 2.41, 2.04, 1.90]), P(3.08), kind='ratio', fmt=PCT, bold=True)
qrow('nnpa', 'NNPA', P([1.42, 1.29, 1.28, 1.04, 0.83, 0.77]), P(1.46), kind='ratio', fmt=PCT, bold=True)
qrow('pcr', 'Stage-3 coverage (PCR)', P([54.3, 55.4, 56.1, 57.6, 59.9, 59.8]), P(53.5), kind='ratio', fmt=PCT1)
qrow('c1', 'Stage-1 ECL rate (ECL model)', P([0.9, 0.9, 0.8, 0.9, 1.2, 1.1]), P(0.9), kind='ratio', fmt=PCT1)
qrow('c2', 'Stage-2 ECL rate (ECL model)', P([21.5, 21.7, 22.6, 22.2, 22.0, 22.6]), P(19.2), kind='ratio', fmt=PCT1)
qrow('ecl', 'Total ECL allowance (Rs Cr)', [1978, 1989, 1989, 1942, 1877, 1844], 1906, kind='stock')
qrow('ecl_p', 'ECL / receivables (computed)', f='=[ecl]/[rec]', fmt=PCT, kind='ratio')
qrow('ovl', 'Management overlay held within ECL (Rs Cr)', [None, 28, 121, 220, 70, 100], None, kind='none')
qrow('gs3', 'Stage-3 receivables (Rs Cr, = GNPA % x receivables)', f='=[gnpa]*[rec]', kind='stock')

qsec('6. BALANCE SHEET (period-end)')
qhdr('Rs Cr')
qrow('loans', 'Loans (net of provisions)', [54629, 57856, 55224, 54984, 56392, 56532], 53935, kind='stock')
qrow('cash', 'Cash & bank balances', [2266, 3333, 2507, 2320, 3983, 3759], 2738, kind='stock')
qrow('inv', 'Investments', [6329, 5906, 6855, 6374, 6686, 7980], 6235, kind='stock')
qrow('ofa', 'Other financial assets', [659, 656, 667, 598, 655, 772], 514, kind='stock')
qrow('ppe', 'PP&E, intangibles & right-of-use', [302, 277, 253, 231, 211, 238], 330, kind='stock')
qrow('taxa', 'Current & deferred tax assets', [461, 484, 531, 473, 464, 474], 450, kind='stock')
qrow('onfa', 'Other non-financial assets', [1362, 1350, 1328, 1348, 1317, 1348], 1344, kind='stock')
qrow('ta', 'Total assets', f='=[loans]+[cash]+[inv]+[ofa]+[ppe]+[taxa]+[onfa]', kind='stock', bold=True, shade=True)
qrow('esc', 'Equity share capital', [952, 952, 952, 952, 952, 952], 951, kind='stock')
qrow('oe', 'Other equity', [13390, 13838, 14401, 14774, 15440, 16220], 12830, kind='stock')
qrow('nw', 'Net worth', f='=[esc]+[oe]', kind='stock', bold=True)
qrow('borr', 'Borrowings', [46180, 49225, 46216, 44064, 47176, 47850], 44947, kind='stock')
qrow('ofl', 'Other financial liabilities', [3661, 4028, 3912, 4565, 4112, 3994], 4974, kind='stock')
qrow('prov', 'Provisions', [701, 739, 804, 808, 844, 884], 677, kind='stock')
qrow('onfl', 'Other non-financial liabilities (incl. current tax)', [1125, 1080, 1080, 1166, 1184, 1203], 1167,
     kind='stock')
qrow('tle', 'Total liabilities & equity', f='=[nw]+[borr]+[ofl]+[prov]+[onfl]', kind='stock', bold=True)
qrow('bs_chk', 'Check: assets - liabilities (rounding only, +/-2)', f='=[ta]-[tle]', kind='none')
qrow('bvps', 'Book value per share (Rs)', f='=[nw]/([esc]/10)', fmt=NUM, kind='stock')

qsec('7. BORROWINGS, LIQUIDITY & CAPITAL')
qhdr('Mix / ratio')
qrow('bm_wc', 'Mix - working-capital demand loans', P([67, 62, 63, 61, 62, 64]), P(67), kind='ratio', fmt=PCT1)
qrow('bm_cp', 'Mix - commercial paper', P([4, 1, 0, 0, 0, 0]), P(0), kind='ratio', fmt=PCT1)
qrow('bm_ncd', 'Mix - NCDs', P([12, 15, 14, 15, 14, 13]), P(14), kind='ratio', fmt=PCT1)
qrow('bm_tl', 'Mix - term loans', P([17, 22, 23, 24, 24, 23]), P(19), kind='ratio', fmt=PCT1)
qrow('de', 'Borrowings / net worth (x)', f='=[borr]/[nw]', fmt=XR, kind='stock')
qrow('crar', 'CRAR', P([23.2, 22.5, 24.4, 25.5, 25.6, 26.5]), P(22.9), kind='ratio', fmt=PCT1, bold=True)
qrow('t1', 'Tier I', P([17.9, 17.5, 19.1, 20.0, 20.3, 21.2]), P(17.5), kind='ratio', fmt=PCT1)
qrow('ms', 'Market share - cards-in-force (Q2FY27: YTD to Aug-26)', [None, None, None, P(18.6), None, P(18.5)], None,
     kind='none', fmt=PCT1)
qt.r += 1
qt.note('Analyst commentary: the H1FY27 recovery is a credit story. PAT rose 44% YoY (Q2 +75%) because gross credit cost '
        'fell from 9.0% to 5.6% and GNPA to 1.90%, the lowest since Covid. Revenue momentum is soft: receivables are flat '
        'year on year (Rs 58,376 Cr), interest income is slightly down in H1 and cost to income has moved up to 58.7% on '
        'spend-linked costs. The next leg depends on receivables resuming growth in H2 (festive spends, EMI conversion) and '
        'on holding NIM near 10.8% as funding costs rise. Q1FY26 balance-sheet receivables (Rs 56,607 Cr) are as presented.',
        to='M', height=66)

###############################################################################
# Executive Summary
###############################################################################
es = Sheet('ES', 'SBI CARDS AND PAYMENT SERVICES LTD - FINANCIAL MODEL - EXECUTIVE SUMMARY', width_a=34, col_w=13)
es.note('An independently built model for SBI Cards and Payment Services Ltd (NSE: SBICARD / BSE: 543066), India\'s '
        'second-largest and only listed pure-play credit-card issuer. FY23A-FY26A audited; FY27E-FY30E forecast, rebased '
        'to H1FY27 actuals and the Q2FY27 earnings call (23-Oct-2026). Rs Crore unless stated.', height=40)


def textrow(label, text, height=None):
    r = es.r
    es.ws[f'A{r}'] = label
    es.ws[f'A{r}'].font = F('x', True)
    es.ws[f'A{r}'].alignment = Alignment(vertical='top', wrap_text=True)
    es.ws[f'B{r}'] = text
    es.ws[f'B{r}'].font = F('x')
    es.ws[f'B{r}'].alignment = Alignment(vertical='top', wrap_text=True)
    es.ws.merge_cells(f'B{r}:I{r}')
    es.ws.row_dimensions[r].height = height or max(15, 13.5 * (len(text) // 118 + 1))
    es.r += 1


es.section('1. Key Strategic Snapshot (AR2026, Q2FY27 presentation and call)')
for lab, txt in [
    ('Business', 'Credit-card issuing NBFC (middle layer, but complying with upper-layer norms as an SBI group lending '
     'entity). Revenue is roughly half interest on receivables and half fees: interchange, instance-based charges, '
     'membership fees and network incentives. No subsidiary; single reportable segment.'),
    ('Ownership & rating', 'State Bank of India 68.58%; mutual funds 13.0%, FPI 7.1%, insurers 6.7% (Sep-26). CRISIL / '
     'ICRA AAA (Stable) and A1+.'),
    ('Scale (Sep-26)', '2.32 crore cards-in-force (+8% YoY; 18.5% share, second), receivables Rs 58,376 Cr (-2% YoY), Q2 '
     'spends Rs 110,689 Cr (+3%; retail +6%), new accounts 11.06 lakh (+18%).'),
    ('Q2FY27', 'PAT Rs 778 Cr (+75% YoY), RoAA 4.4%, RoAE 18.4%; yield 16.1%, cost of funds 6.6% (daily average 6.8%), NIM '
     '10.8%, cost to income 58.7%.'),
    ('Asset quality', 'GNPA 1.90% / NNPA 0.77% (Jun-26: 2.04% / 0.83%); gross credit cost 5.6% (Q2FY26: 9.0%); Rs 100 Cr '
     'management overlay for macro uncertainty (West Asia conflict).'),
    ('FY26A', 'Total income Rs 20,708 Cr (+11%), PAT Rs 2,167 Cr (+13%), RoAA 3.2%, RoAE 14.6%, spends Rs 4.30 lakh crore '
     '(+29%), receivables Rs 56,926 Cr (+2%).'),
    ('Capital & dividend', 'CRAR 26.5% / Tier I 21.2% (Sep-26) against a 15% minimum; interim dividend Rs 2.50 a share in '
     'each of FY22-26 (about 11% payout in FY26). No equity raise needed in the forecast.'),
    ('FY27 guidance', 'New accounts above 10 lakh a quarter; retail spend growth mid-to-high teens; receivables growth to '
     'resume from Q3; NIM range-bound; cost to income 57-59%; gross credit cost about 6% (5.5-6% comfort range).')]:
    textrow(lab, txt)

es.section('2. Model Outputs', years=True)


def out(key, label, src, fmt=NUM0, bold=False):
    es.row(key, label, f=f'=[{src}]', fmt=fmt, bold=bold)


out('cif', 'Cards-in-force (crore)', 'DA!cif', NUM)
out('spends', 'Total spends', 'DA!spends')
out('rec', 'Gross receivables', 'DA!rec', NUM0, True)
out('recg', 'Receivables growth', 'DA!rec_g', PCT1)
out('ti', 'Total income', 'PL!totinc')
out('nti', 'Net total income', 'PL!nti')
out('opex', 'Operating cost', 'PL!opex')
out('ppop', 'PPOP', 'PL!ppop')
out('imp', 'Credit cost', 'PL!imp')
out('pat', 'PAT', 'PL!pat', NUM0, True)
out('patg', 'PAT growth', 'PL!pat_g', PCT1)
out('nw', 'Net worth', 'BS!nw')
out('yld', 'Yield on receivables', 'SP!yld', PCT)
out('cof', 'Cost of funds', 'SP!cof', PCT)
out('nim', 'NIM', 'SP!nim_m', PCT)
out('cti', 'Cost to income', 'PL!cti', PCT)
out('gcc', 'Gross credit cost', 'PL!gcc', PCT)
out('gnpa', 'GNPA', 'AQ!gnpa_p', PCT)
out('nnpa', 'NNPA', 'AQ!nnpa_p', PCT)
out('roa', 'RoAA', 'RT!v_roaa', PCT, True)
out('roe', 'RoAE', 'RT!v_roae', PCT, True)
out('crar', 'CRAR', 'CA!crar', PCT)
out('eps', 'EPS (Rs)', 'RT!v_eps', NUM, True)
out('bvps', 'Book value per share (Rs)', 'RT!v_bv', NUM)
out('pe', 'P/E at CMP (x)', 'RT!v_pe', XR)
out('pbv', 'P/BV at CMP (x)', 'RT!v_pbv', XR)
out('pabv', 'P/ABV at CMP (x)', 'RT!v_pabv', XR)
es.row('chk', 'Balance-sheet CHECK (0 = ties)', f='=[BS!chk]')
es.row('cmp', 'CMP used (Rs)', f="=Ratios!$B$3", fmt=NUM)

es.section('3. Key Judgements & Risks')
for lab, txt in [
    ('Earnings driver', 'The FY27E PAT jump comes mainly from credit-cost normalisation (8.8% to about 6.1% on the model '
     'basis); from FY28E growth depends on receivables. Each 25 bp of gross credit cost on FY28E average receivables is '
     'about Rs 165 Cr pre-tax.'),
    ('Receivables', 'Receivables were flat for four quarters. The model assumes 9% growth in FY27E and 13-13.5% '
     'afterwards; management has not guided a number.'),
    ('Margin', 'Short-tenor bank borrowing reprices in 60-75 days. A further 25 bp on FY28E average borrowings costs about '
     'Rs 120 Cr before pass-through; the model assumes EMI repricing absorbs part of it, so NIM drifts only modestly.'),
    ('Fees & regulation', 'Interchange is the largest fee line and was helped by network rate increases in Q2FY27. Any '
     'regulatory action on interchange or card charges, or a shift of spends to low-yield UPI-on-RuPay, is the main '
     'downside to the fee build.'),
    ('Capital', 'Retained earnings outrun risk-weighted asset growth, so CRAR climbs and RoAE flattens unless payout or '
     'growth rises. Dividend assumptions are deliberately conservative.')]:
    textrow(lab, txt)

es.section('4. Tab Map')
for name, desc in [
    ('Ratios', 'Rs Mn P&L and balance sheet, growth, asset quality, model and company ratios, valuation (CMP in B3), '
     'Du Pont.'),
    ('Segment Profile', 'Revenue composition; live yield, fee-income and cost-of-funds builds; borrowing mix; card '
     'portfolio profile.'),
    ('PL / BS', 'Audited FY23A-26A (FY22A memo) and FY27E-30E forecast with driver blocks; cash is the balancing item.'),
    ('Cards-Spends-AUM', 'Cards, new accounts, attrition, spends, receivables, mix and productivity.'),
    ('Quarterly', 'Q1FY26-Q2FY27: P&L, revenue mix, business metrics, reported ratios, asset quality, balance sheet and '
     'capital with QoQ, YoY and H1 comparison.'),
    ('Asset Quality', 'GNPA / NNPA / coverage, credit cost, stage and segment tables, PD / LGD, NPA movement.'),
    ('Capital Adequacy', 'Tier I / Tier II rebuild, RWA, ratios, leverage.'),
    ('Q2FY27 Guidance Map', 'Each guidance item mapped to its model driver and output; H2FY27 implied by the forecast.')]:
    textrow(name, desc)
textrow('Colour code', 'Blue = hard-coded input (filings or house assumption); black = formula; red-free CHECK rows '
        'should read zero. Source detail: SBICARD_Financial_Data_Extract.md.')

###############################################################################
# resolve all formulas
###############################################################################
for code, s in REG.items():
    s.resolve(QTR_PREV if code == 'QT' else ANNUAL_PREV)

for c in ['K']:
    rt.ws[f'{c}{rt.rows["v_eps"]}'].number_format = NUM

###############################################################################
# Guidance Map
###############################################################################
gm = wb.create_sheet(SHEETS['GM'])
gm.sheet_view.showGridLines = False
gm['A1'] = 'SBI CARD - Q2FY27 MANAGEMENT GUIDANCE MAPPED TO MODEL DRIVERS'
gm['A1'].font = F('title')
heads = ['Parameter', 'Management guidance (Q2FY27 call, 23-Oct-2026, unless stated)', 'Model driver (cells)', 'FY27E',
         'FY28E', 'FY29E', 'How applied / comment']
for i, h in enumerate(heads):
    c = gm.cell(row=3, column=i + 1, value=h)
    c.font = F('x', True)
    c.fill = PatternFill("solid", fgColor="BDD7EE")
    c.alignment = Alignment(wrap_text=True, vertical='center')
for col, w in zip('ABCDEFG', [30, 50, 30, 13, 13, 13, 66]):
    gm.column_dimensions[col].width = w


def drv(code, key):
    s = REG[code]
    return f"{SHEETS[code]}!F{s.rows[key]}:H{s.rows[key]}"


def lk(code, key, col):
    return f"='{SHEETS[code]}'!{col}{REG[code].rows[key]}"


items = [
    ('New accounts (lakh)', 'Maintain a run-rate above 1 million new accounts a quarter (Q1 10.23 lakh, Q2 11.06 lakh)',
     ('DA', 'na'), ('DA', 'na'), NUM, 'FY27E 43.8 lakh = H1 21.3 + two quarters of ~11.2 lakh.'),
    ('Cards-in-force (crore)', 'Not guided (Sep-26 2.32 crore, +8% YoY)', ('DA', 'attr'), ('DA', 'cif'), NUM,
     'New accounts less ~9.5-10% attrition.'),
    ('Retail spend growth', 'Mid-teens to high teens for FY27; strong early festive trends', ('DA', 'g_rpc'),
     ('DA', 'ret_g'), PCT1, 'Below the guided band: H1 was +10% YoY, so ~14.5% already needs ~19% in H2.'),
    ("Spend per card (Rs '000)", 'Q3 spend per card to be above Rs 1.70 lakh (Q2 Rs 1.67 lakh, retail)', ('DA', 'g_rpc'),
     ('DA', 'rpc'), NUM1, 'Model figure is the full-year retail spend per two-point average card.'),
    ('Corporate spends share', 'Keep corporate below 20% of spends; margin-led, opportunistic', ('DA', 'g_corp'),
     ('DA', 'corp_sh'), PCT1, 'Corporate spends -6% FY27E, +10% after.'),
    ('Receivables growth', 'Growth to resume from Q3 / H2; no full-year number ("early days")', ('DA', 'g_rec'),
     ('DA', 'rec_g'), PCT1, 'House estimate; H1FY27 was +2.5% on March.'),
    ('Revolver / EMI mix', 'Revolver stable at 22% with downward bias in new cohorts; build EMI book (33%)',
     ('DA', 'mix_r'), ('DA', 'iea'), PCT1, 'Output shown is interest-earning share (revolver + EMI).'),
    ('Portfolio yield', 'EMI rates raised (~16% to ~17%); pass higher cost on to incremental EMI book (Q2 16.1%)',
     ('SP', 'calib'), ('SP', 'yld'), PCT, 'Two-point average basis, ~30 bp above the company basis.'),
    ('Cost of funds', 'Rising: at least +50 bp repo expected; T-bill rates also up; 60-75 day lag (Q2 6.6%)',
     ('SP', 'r_bank'), ('SP', 'cof'), PCT, 'Blended ~6.85% FY27E, ~7.2% FY28E.'),
    ('NIM', 'Range-bound; defended through borrowing mix and EMI build (Q2 10.8%)', ('SP', 'calib'), ('SP', 'nim_m'),
     PCT, 'Company definition on a two-point average (~15-20 bp above reported basis).'),
    ('Interchange rate', 'Network rate increases sustainable "within a range" (Q2 ~1.35% of spends)', ('SP', 'ic_rate'),
     ('SP', 'ic_rate'), PCT3, 'H1 ~1.29%; FY27E 1.27% with slight fade.'),
    ('Instance-based fee growth', 'Grow in line with cards-in-force', ('SP', 'inst_pc'), ('PL', 'f_inst'), NUM0,
     'Rs 1,160-1,165 per average card.'),
    ('Cost to income', '57-59% for FY27; reduce further later if possible (H1 58.7%)', ('PL', 'a_promo'), ('PL', 'cti'),
     PCT, 'Output of the operating-cost lines; no FY28 guidance.'),
    ('Operating cost (Rs Cr)', 'Q3 to carry festive spend', ('PL', 'a_promo'), ('PL', 'opex'), NUM0, 'Output.'),
    ('Gross credit cost', 'About 6% for FY27 (5.5-6% comfortable; little further moderation expected)', ('PL', 'a_gcc'),
     ('PL', 'gcc'), PCT, 'FY27E 6.10% on two-point average (H1 6.1% reported).'),
    ('GNPA', 'Not guided (Q2 1.90%, lowest post-Covid)', ('AQ', 'gnpa_p'), ('AQ', 'gnpa_p'), PCT,
     'Held about 2% - slight normalisation as the book grows.'),
    ('NNPA', 'Not guided (Q2 0.77%)', ('AQ', 'pcr'), ('AQ', 'nnpa_p'), PCT, 'Output.'),
    ('Provision coverage', 'Not guided (Q2 59.8%); Rs 100 Cr overlay retained', ('AQ', 'pcr'), ('AQ', 'pcr'), PCT,
     'PCR eased to 58.5-59.5%; overlay not modelled separately.'),
    ('PAT (Rs Cr)', 'Not guided (H1FY27A Rs 1,442 Cr)', None, ('PL', 'pat'), NUM0, 'Output.'),
    ('PAT growth', 'Not guided', None, ('PL', 'pat_g'), PCT1, 'Output.'),
    ('RoAA', 'Not guided (Q2 4.4%)', None, ('RT', 'v_roaa'), PCT, 'Output.'),
    ('RoAE', 'Not guided (Q2 18.4%)', None, ('RT', 'v_roae'), PCT, 'Output.'),
    ('CRAR', '"Comfortable" (26.5% at Sep-26); no raise discussed', ('CA', 'dens'), ('CA', 'crar'), PCT,
     'Builds on retention; no raise.'),
    ('Debt / equity (x)', 'Not guided (Sep-26 2.8x)', ('BS', 'a_lev'), ('CA', 'de'), XR, 'Output.'),
    ('Effective tax rate', 'Not guided (H1FY27A 25.6%)', ('PL', 'a_etr'), ('PL', 'etr'), PCT, 'Statutory 25.17% plus CSR.'),
    ('Dividend per share (Rs)', 'Not guided (Rs 2.50 in FY22-26)', ('PL', 'a_dps'), ('PL', 'dps'), NUM,
     'House assumption.'),
    ('Funding & products (qualitative)', 'Optimise lender / tenor / instrument mix (WC loans 70-80 bp cheaper than CP); '
     'new co-brands (Google Pay Flex, secured card on YONO); banca and Tier 2-3 push', None, None, None,
     'Reflected only through the cost-of-funds and new-account drivers.'),
    ('Regulatory / macro overhangs', 'Sector scrutiny of fee income; West Asia conflict, inflation and rate hikes may '
     'pressure household cash flows', None, None, None, 'Not separately modelled; see Executive Summary risks.'),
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
        gm.cell(r, col).alignment = Alignment(wrap_text=True, vertical='top')
    r += 1
gm.cell(r + 1, 1, 'Units: Rs Crore unless stated. FY28E-FY29E items not guided by management are house assumptions. '
                  'H1FY27 actuals are on the Quarterly tab (column K).').font = F('note')

r += 3
gm.cell(r, 1, 'H1FY27 ACTUALS vs FY27E (Rs Cr) - what the full-year forecast implies for H2').font = F('section')
r += 1
for i, h in enumerate(['Line', 'H1FY26A', 'H1FY27A', 'FY27E', 'Implied H2FY27E', 'H2FY26A', 'Implied H2 YoY']):
    c = gm.cell(row=r, column=i + 1, value=h)
    c.font = F('x', True)
    c.fill = PatternFill("solid", fgColor="BDD7EE")
    c.alignment = Alignment(wrap_text=True, vertical='center')
r += 1
q = REG['QT'].rows
p = REG['PL'].rows


def qs(key, col):
    return f"Quarterly!{col}{q[key]}"


for lab, qk, pk in [('Total income', ['ti'], 'totinc'), ('Interest income', ['int'], 'int_tot'),
                    ('Fees & commission income', ['fee'], 'fees'), ('Finance costs', ['fc'], 'fc'),
                    ('Operating cost', ['opex'], 'opex'), ('PPOP', ['ppop'], 'ppop'),
                    ('Credit cost', ['imp'], 'imp'), ('Profit before tax', ['pbt'], 'pbt'),
                    ('Profit after tax', ['pat'], 'pat'), ('Total spends', ['spends'], None)]:
    k = qk[0]
    gm.cell(r, 1, lab).font = F('x', True)
    gm.cell(r, 2, f"={qs(k, 'J')}")
    gm.cell(r, 3, f"={qs(k, 'K')}")
    gm.cell(r, 4, f"=PL!F{p[pk]}" if pk else f"='Cards-Spends-AUM'!F{REG['DA'].rows['spends']}")
    gm.cell(r, 5, f'=D{r}-C{r}')
    gm.cell(r, 6, f"={qs(k, 'D')}+{qs(k, 'E')}")
    gm.cell(r, 7, f'=E{r}/F{r}-1')
    for col in range(2, 7):
        gm.cell(r, col).number_format = NUM0
        gm.cell(r, col).font = F('x')
    gm.cell(r, 7).number_format = PCT1
    gm.cell(r, 7).font = F('x')
    r += 1
gm.freeze_panes = 'A4'

for code in ['PL', 'BS', 'DA', 'SP', 'AQ', 'CA', 'RT']:
    ws = REG[code].ws
    hdr_row = next(rr for rr in range(1, 14) if ws[f'B{rr}'].value == 'FY23A')
    ws.freeze_panes = f'B{hdr_row + 1}'
qws = REG['QT'].ws
hdr_row = next(rr for rr in range(1, 14) if qws[f'B{rr}'].value == 'Q1FY26')
qws.freeze_panes = f'B{hdr_row + 1}'
for s in wb.worksheets:
    s.page_setup.orientation = 'landscape'
    s.page_setup.paperSize = 9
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
