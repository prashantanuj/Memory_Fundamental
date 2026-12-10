# -*- coding: utf-8 -*-
"""
Nuvama Wealth Management Ltd - financial model (CONSOLIDATED). Rs Cr unless stated; FY = Apr-Mar.
Fee / spread based wealth, asset-services and capital-markets platform - NOT a lender, so the 9-tab
NBFC pattern is not used (same 7-tab + Notes layout as 360 ONE WAM).
History FY22A-FY26A, forecast FY27E-FY30E, quarterly Q1FY26-Q2FY27.
Run:  python -I build_nuvama_model.py      (rebuilds the workbook; CMP in Assumptions is preserved)
"""
import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

OUT = r"D:\AI Work\Financial Services Model\Nuvama Wealth Management Ltd\Financial Model\Nuvama Wealth Management Ltd Financial Model.xlsx"

HC = ['B', 'C', 'D', 'E', 'F']            # FY22A..FY26A
FC = ['G', 'H', 'I', 'J']                 # FY27E..FY30E
AC = HC + FC
YRS = ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A', 'FY27E', 'FY28E', 'FY29E', 'FY30E']
def prev(c): return AC[AC.index(c) - 1] if AC.index(c) > 0 else None

BLUE = "0000FF"
F_BOLD = Font(bold=True)
F_TITLE = Font(bold=True, size=13)
F_NOTE = Font(italic=True, size=9, color="595959")
FILL_SEC = PatternFill("solid", fgColor="1F4E78")
FILL_SUB = PatternFill("solid", fgColor="D9E1F2")
FILL_FC = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
N0, N1, N2 = '#,##0;(#,##0);"-"', '#,##0.0;(#,##0.0);"-"', '#,##0.00;(#,##0.00);"-"'
P1, P2 = '0.0%;(0.0%);"-"', '0.00%;(0.00%);"-"'
X2 = '0.00"x"'

wb = openpyxl.Workbook()
wb.remove(wb.active)
SPECS, ROWS, CUR = {}, {}, [None]

def q(sheet): return "'%s'" % sheet

def R(sheet, key): return ROWS[sheet][key]

def X(sheet, key, c):                       # cross-sheet reference
    return "%s!%s%d" % (q(sheet), c, R(sheet, key))

def L(key, c):                              # same-sheet reference
    return "%s%d" % (c, R(CUR[0], key))

def row(key, label, hist=None, fc=None, fmt=N1, bold=False, ind=0, note=None, fill=None, kind='row'):
    return dict(key=key, label=label, hist=hist, fc=fc, fmt=fmt, bold=bold, ind=ind, note=note, fill=fill, kind=kind)

def sec(label): return dict(kind='sec', label=label, key=None)
def blank(): return dict(kind='blank', label='', key=None)
def sub(label): return dict(kind='sub', label=label, key=None)
def text(label): return dict(kind='text', label=label, key=None)

def define(sheet, title, rows, first_row=6, widths=(54, 12), freeze='B6'):
    SPECS[sheet] = dict(title=title, rows=rows, first=first_row, widths=widths, freeze=freeze)
    ROWS[sheet] = {}
    r = first_row
    for s in rows:
        s['r'] = r
        if s.get('key'): ROWS[sheet][s['key']] = r
        r += 1

def cell_value(spec_val, c, idx):
    """spec_val: None | list (per col) | callable(c) -> formula or None"""
    if spec_val is None: return None
    if callable(spec_val): return spec_val(c)
    v = spec_val[idx]
    return v

def write_sheet(sheet):
    sp = SPECS[sheet]
    ws = wb.create_sheet(sheet)
    CUR[0] = sheet
    ws['A1'] = "Nuvama Wealth Management Ltd"; ws['A1'].font = F_TITLE
    ws['A2'] = sp['title']; ws['A2'].font = F_NOTE
    ws['A3'] = "Rs Cr unless stated | consolidated | blue = hard-coded input, black = formula, shaded = forecast"
    ws['A3'].font = F_NOTE
    # header row 5
    ws['A5'] = "Particulars"
    for i, c in enumerate(AC):
        ws[c + '5'] = YRS[i]
    for c in ['A'] + AC:
        ws[c + '5'].font = Font(bold=True, color="FFFFFF"); ws[c + '5'].fill = FILL_SEC
        ws[c + '5'].alignment = Alignment(horizontal='center' if c != 'A' else 'left')
    ws.column_dimensions['A'].width = sp['widths'][0]
    for c in AC: ws.column_dimensions[c].width = sp['widths'][1]
    ws.freeze_panes = sp['freeze']
    for s in sp['rows']:
        r = s['r']
        if s['kind'] == 'blank': continue
        if s['kind'] == 'sec':
            ws['A%d' % r] = s['label']
            for c in ['A'] + AC:
                ws['%s%d' % (c, r)].fill = FILL_SEC; ws['%s%d' % (c, r)].font = Font(bold=True, color="FFFFFF")
            continue
        if s['kind'] == 'sub':
            ws['A%d' % r] = s['label']
            for c in ['A'] + AC:
                ws['%s%d' % (c, r)].fill = FILL_SUB; ws['%s%d' % (c, r)].font = F_BOLD
            continue
        if s['kind'] == 'text':
            ws['A%d' % r] = s['label']; ws['A%d' % r].font = F_NOTE; continue
        ws['A%d' % r] = ("   " * s['ind']) + s['label']
        if s['bold']: ws['A%d' % r].font = F_BOLD
        for i, c in enumerate(AC):
            is_h = c in HC
            idx = i if is_h else i - len(HC)
            v = cell_value(s['hist'] if is_h else s['fc'], c, idx)
            if v is None or v == '': continue
            cl = ws['%s%d' % (c, r)]
            cl.value = v
            cl.number_format = s['fmt']
            hard = not (isinstance(v, str) and v.startswith('='))
            cl.font = Font(bold=s['bold'], color=BLUE if hard else "000000")
            if not is_h: cl.fill = FILL_FC
        if s['note']:
            ws['K%d' % r] = s['note']; ws['K%d' % r].font = F_NOTE
    return ws

def g(sheet, key, c):                       # YoY growth helper (same sheet)
    p = prev(c)
    return None if p is None else "=IFERROR(%s/%s-1,\"\")" % (L(key, c), L(key, p))

A = 'Assumptions'; RM = 'Revenue Model'; PL = 'P&L'; BS = 'Balance Sheet'; CF = 'Cash Flow'; RT = 'Ratios'; QT = 'Quarterly'; NT = 'Notes'

def keys(sheet, ks): return lambda c: "=" + "+".join(L(k, c) for k in ks)
def prv(key, c): return L(key, prev(c))
def avg_(key, c): return "AVERAGE(%s,%s)" % (prv(key, c), L(key, c))
def from_(col, f):                      # formula only from a given historical column
    return lambda c: None if c in HC and HC.index(c) < HC.index(col) else f(c)
def grow(key, akey): return lambda c: "=%s*(1+%s)" % (prv(key, c), X(A, akey, c))
def inp(akey): return lambda c: "=" + X(A, akey, c)
def ratio(a, b): return lambda c: "=%s/%s" % (L(a, c), L(b, c))
def yoy(sheet, key): return lambda c: "=%s/%s-1" % (X(sheet, key, c), X(sheet, key, prev(c)))
def link(sheet, key): return lambda c: "=" + X(sheet, key, c)

# ------------------------------------------------------------------ Revenue Model ----
rm_rows = [
    sec("A. NUVAMA WEALTH (affluent and HNI)"),
    row('w_ca', "Client assets, closing", [50889, 52575, 77930, 93846, 107110], grow('w_ca', 'as_w_g'), N0, bold=True),
    row('w_ca_g', "  YoY growth", from_('C', lambda c: g(RM, 'w_ca', c)), lambda c: g(RM, 'w_ca', c), P1),
    row('w_loan', "  of which loan book", [None, None, None, 2806, 4932], grow('w_loan', 'as_wl_g'), N0, ind=1),
    row('w_mpis', "  of which MPIS (managed products and investment solutions)", [None, None, None, 29768, 39227], None, N0, ind=1),
    row('w_nnm', "  MPIS net new money", [None, None, None, 6460, 8920], None, N0, ind=1),
    row('w_yld', "Revenue / average client assets", from_('C', lambda c: "=%s/%s" % (L('w_rev', c), avg_('w_ca', c))), inp('as_w_y'), P2),
    row('w_rev', "Nuvama Wealth revenue", [409, 574, 669, 817, 960], lambda c: "=%s*%s" % (avg_('w_ca', c), L('w_yld', c)), N0, bold=True,
        note="Net of funding cost: lending spread, MPIS, broking and other fees"),
    row('w_pbt', "Nuvama Wealth operating PBT (reported)", [84, 177, 231, 269, 330], None, N0),
    row('w_cti', "  Cost / income", lambda c: "=1-%s/%s" % (L('w_pbt', c), L('w_rev', c)), None, P1),
    blank(),
    sec("B. NUVAMA PRIVATE (UHNI and family offices)"),
    row('p_ca', "Client assets, closing", [119540, 129391, 169904, 199452, 206677], grow('p_ca', 'as_p_g'), N0, bold=True),
    row('p_arr', "ARR-earning assets, closing", [None, None, None, 44457, 54021], grow('p_arr', 'as_parr_g'), N0),
    row('p_nnm', "  ARR net new money", [None, None, None, 10097, 9630], None, N0, ind=1),
    row('p_ret', "ARR revenue / average ARR assets", from_('F', lambda c: "=%s/%s" % (L('p_arrrev', c), avg_('p_arr', c))), inp('as_parr_y'), P2),
    row('p_arrrev', "ARR revenue", [None, None, None, 342, 447], lambda c: "=%s*%s" % (avg_('p_arr', c), L('p_ret', c)), N0, ind=1,
        note="History = ARR share quoted by the company (56% FY25, 59% FY26) x revenue"),
    row('p_tbr', "Transactional revenue", [None, None, None, 269, 311], inp('as_p_tbr'), N0, ind=1),
    row('p_rev', "Nuvama Private revenue", [341, 442, 519, 611, 758], lambda c: "=%s+%s" % (L('p_arrrev', c), L('p_tbr', c)), N0, bold=True),
    row('p_pbt', "Nuvama Private operating PBT (reported)", [119, 159, 185, 206, 256], None, N0),
    row('p_cti', "  Cost / income", lambda c: "=1-%s/%s" % (L('p_pbt', c), L('p_rev', c)), None, P1),
    blank(),
    sec("C. ASSET MANAGEMENT (alternatives: private markets, public markets, commercial real estate)"),
    row('am_ca', "AUM, closing", [3856, 5581, 6967, 11307, 12807], grow('am_ca', 'as_am_g'), N0),
    row('am_fp', "Fee-paying AUM, closing", [3001, 3912, 5495, 10457, 10896], grow('am_fp', 'as_am_g'), N0, bold=True),
    row('am_y', "Management fee / average fee-paying AUM", from_('C', lambda c: "=%s/%s" % (L('am_fee', c), avg_('am_fp', c))), inp('as_am_y'), P2),
    row('am_fee', "Management fees (incl. CRE JV strategy)", [13, 36, 45, 59, 77], lambda c: "=%s*%s" % (avg_('am_fp', c), L('am_y', c)), N0, ind=1),
    row('am_adj', "Other / carry / JV-fee and distribution-cost adjustments", lambda c: "=%s-%s" % (L('am_rev', c), L('am_fee', c)), inp('as_am_adj'), N0, ind=1),
    row('am_rev', "Asset Management revenue (reported)", [20, 68, 63, 59, 57], lambda c: "=%s+%s" % (L('am_fee', c), L('am_adj', c)), N0, bold=True),
    blank(),
    sec("D. ASSET SERVICES (clearing and custody)"),
    row('as_ca', "Assets under clearing and custody, closing", [38708, 43532, 91156, 126046, 125954], grow('as_ca', 'as_as_g'), N0, bold=True),
    row('as_ca_g', "  YoY growth", from_('C', lambda c: g(RM, 'as_ca', c)), lambda c: g(RM, 'as_ca', c), P1),
    row('as_y', "Revenue / average client assets", from_('C', lambda c: "=%s/%s" % (L('as_rev', c), avg_('as_ca', c))), inp('as_as_y'), P2,
        note="Revenue is largely spread on client cash collateral (net of funding cost)"),
    row('as_rev', "Asset Services revenue", [171, 158, 329, 655, 734], lambda c: "=%s*%s" % (avg_('as_ca', c), L('as_y', c)), N0, bold=True),
    blank(),
    sec("E. CAPITAL MARKETS (institutional equities, investment banking, fixed income)"),
    row('cm_rev', "Capital Markets revenue", [389, 331, 476, 759, 613], grow('cm_rev', 'as_cm_g'), N0, bold=True),
    blank(),
    sec("F. CONSOLIDATED NET REVENUE (management basis: net of finance cost and variable business expense)"),
    row('c_wm', "Wealth Management (Wealth + Private)", keys(RM, ['w_rev', 'p_rev']), keys(RM, ['w_rev', 'p_rev']), N0),
    row('c_am', "Asset Management", link(RM, 'am_rev'), link(RM, 'am_rev'), N0),
    row('c_as', "Asset Services", link(RM, 'as_rev'), link(RM, 'as_rev'), N0),
    row('c_cm', "Capital Markets", link(RM, 'cm_rev'), link(RM, 'cm_rev'), N0),
    row('c_oth', "Corporate, other and eliminations", lambda c: "=%s-%s-%s-%s-%s" % (L('c_tr', c), L('c_wm', c), L('c_am', c), L('c_as', c), L('c_cm', c)), [0, 0, 0, 0], N0),
    row('c_tr', "Total net revenue", [1322, 1575, 2063, 2901, 3122], keys(RM, ['c_wm', 'c_am', 'c_as', 'c_cm', 'c_oth']), N0, bold=True),
    row('c_tr_g', "  YoY growth", from_('C', lambda c: g(RM, 'c_tr', c)), lambda c: g(RM, 'c_tr', c), P1),
    blank(),
    sec("G. COSTS"),
    row('c_emp', "Employee costs", [None, None, None, 1180, 1276], grow('c_emp', 'as_emp_g'), N0, ind=1),
    row('c_opx', "Operating expenses", [None, None, None, 410, 464], grow('c_opx', 'as_opx_g'), N0, ind=1),
    row('c_cost', "Total costs", [925, 1087, 1279, 1590, 1740], keys(RM, ['c_emp', 'c_opx']), N0, bold=True,
        note="FY22-24 = revenue x the cost-to-income the company published (70% / 69% / 62%); employee / opex split n.d."),
    row('c_cti', "  Cost / income", ratio('c_cost', 'c_tr'), ratio('c_cost', 'c_tr'), P1),
    blank(),
    sec("H. CLIENT ASSETS (all businesses)"),
    row('t_ca', "Total client assets", keys(RM, ['w_ca', 'p_ca', 'am_ca', 'as_ca']), keys(RM, ['w_ca', 'p_ca', 'am_ca', 'as_ca']), N0, bold=True),
    row('t_ca_g', "  YoY growth", from_('C', lambda c: g(RM, 't_ca', c)), lambda c: g(RM, 't_ca', c), P1),
]

# ------------------------------------------------------------------ Assumptions ----
def hf(col, f): return from_(col, f)
as_rows = [
    sec("MARKET INPUT"),
    row('cmp', "CMP (Rs) - cell B7", None, None, N2, note="BSE price seen on 10-Dec-2026; overwrite to refresh valuation rows"),
    blank(),
    sec("1. NUVAMA WEALTH  [H1FY27A: client assets +20.6% vs FY26, MPIS +17%, loan book Rs 6,360 Cr]"),
    row('as_w_g', "Client assets growth", hf('C', yoy(RM, 'w_ca')), [0.24, 0.18, 0.17, 0.16], P1),
    row('as_w_y', "Revenue / average client assets", hf('C', link(RM, 'w_yld')), [0.0090, 0.0090, 0.0089, 0.0088], P2),
    row('as_wl_g', "Loan book growth", hf('F', yoy(RM, 'w_loan')), [0.40, 0.22, 0.18, 0.16], P1),
    sub("2. NUVAMA PRIVATE  [guided ARR net new money 22-25% of opening a year; H1FY27 11%; TBR Rs 80-90 Cr a quarter]"),
    row('as_p_g', "Total client assets growth", hf('C', yoy(RM, 'p_ca')), [0.20, 0.15, 0.15, 0.14], P1),
    row('as_parr_g', "ARR-earning assets growth", hf('F', yoy(RM, 'p_arr')), [0.32, 0.25, 0.22, 0.20], P1),
    row('as_parr_y', "ARR revenue / average ARR assets  [H1FY27A 0.91%]", hf('F', link(RM, 'p_ret')), [0.0090, 0.0089, 0.0088, 0.0087], P2),
    row('as_p_tbr', "Transactional revenue (Rs Cr)  [H1FY27A 153]", hf('E', link(RM, 'p_tbr')), [330, 360, 395, 430], N0),
    sub("3. ASSET MANAGEMENT, ASSET SERVICES, CAPITAL MARKETS"),
    row('as_am_g', "AM: AUM and fee-paying AUM growth  [CRE, private credit and SIF launches in H2FY27]", None, [0.15, 0.25, 0.25, 0.22], P1),
    row('as_am_y', "AM: management fee / average fee-paying AUM", hf('C', link(RM, 'am_y')), [0.0072, 0.0074, 0.0075, 0.0076], P2),
    row('as_am_adj', "AM: other income / adjustments (Rs Cr; FY27 has VDF distribution-cost write-off)", hf('B', link(RM, 'am_adj')), [-8, -4, 0, 2], N0),
    row('as_as_g', "Asset Services: client assets growth  [guided c.20% growth]", hf('C', yoy(RM, 'as_ca')), [0.31, 0.18, 0.16, 0.15], P1),
    row('as_as_y', "Asset Services: revenue / average client assets  [H1FY27A 0.70%]", hf('C', link(RM, 'as_y')), [0.0068, 0.0062, 0.0060, 0.0058], P2),
    row('as_cm_g', "Capital Markets revenue growth  [H1FY27A +5% YoY; FY26 -19%]", hf('C', yoy(RM, 'cm_rev')), [0.17, 0.10, 0.12, 0.12], P1),
    sub("4. COSTS, OTHER ITEMS, TAX"),
    row('as_emp_g', "Employee cost growth  [H1FY27A +18%; ESAR charge c.Rs 20 Cr a quarter]", hf('F', yoy(RM, 'c_emp')), [0.22, 0.15, 0.14, 0.13], P1),
    row('as_opx_g', "Opex growth  [guided c.Rs 550 Cr in FY27 incl. new head office]", hf('F', yoy(RM, 'c_opx')), [0.185, 0.10, 0.10, 0.10], P1),
    row('as_assoc', "Share of profit of associate and JV (Rs Cr)", hf('B', link(PL, 'assoc')), [14, 16, 18, 20], N1),
    row('as_exc', "Exceptional charge, pre-tax (Rs Cr)", None, [21, 0, 0, 0], N1, note="Venture Debt Fund pre-closure, Rs 16 Cr post tax, booked Q2FY27"),
    row('as_tax', "Effective tax rate", hf('C', link(PL, 'tax_rate')), [0.25, 0.25, 0.25, 0.25], P1),
    row('as_esop', "Non-cash share-based payment expense (Rs Cr)", hf('B', link(CF, 'esop')), [62, 70, 55, 55], N1),
    sub("5. DIVIDEND AND EQUITY"),
    row('as_payout', "Dividends paid in year as % of PAT", hf('E', link(PL, 'payout')), [0.21, 0.25, 0.30, 0.30], P1,
        note="No H1FY27 interim (gearing 2.9x); FY27 cash = May-26 final of Rs 14 (Rs 255 Cr). Policy under Board review"),
    row('as_newsh', "New shares issued from ESOP / ESAR (Cr, FV Rs 2)", None, [0.30, 0.12, 0.12, 0.12], N2),
    row('as_issue', "Share issue proceeds (Rs Cr)", None, [100, 60, 60, 60], N1),
    sub("6. BALANCE SHEET DRIVERS"),
    row('as_cash', "Cash as % of opening total assets", hf('C', lambda c: "=%s/%s" % (X(BS, 'cash', c), X(BS, 'ta', prev(c)))), [0.015, 0.015, 0.015, 0.015], P1),
    row('as_bank', "Client bank balances as % of assets under clearing", hf('B', lambda c: "=%s/%s" % (X(BS, 'bank', c), X(RM, 'as_ca', c))), [0.135, 0.135, 0.135, 0.135], P1,
        note="Mostly client collateral placed with banks / clearing corporations"),
    row('as_ofl', "Other financial liabilities (client margins) as % of bank balances", hf('B', lambda c: "=%s/%s" % (X(BS, 'ofl', c), X(BS, 'bank', c))), [0.74, 0.74, 0.74, 0.74], P1),
    row('as_tp', "Trade payables as % of bank balances", hf('B', lambda c: "=%s/%s" % (X(BS, 'tp', c), X(BS, 'bank', c))), [0.105, 0.105, 0.105, 0.105], P1),
    row('as_loan', "Loans growth (balance sheet, all segments)", hf('C', yoy(BS, 'loans')), [0.36, 0.21, 0.18, 0.16], P1),
    row('as_shft', "Securities held for trading growth", hf('C', yoy(BS, 'shft')), [0.06, 0.10, 0.10, 0.10], P1),
    row('as_inv_g', "Investments growth", hf('C', yoy(BS, 'inv')), [0.20, 0.15, 0.15, 0.15], P1),
    row('as_tr', "Trade receivables as % of net revenue", hf('B', lambda c: "=%s/%s" % (X(BS, 'tr', c), X(RM, 'c_tr', c))), [0.31, 0.31, 0.31, 0.31], P1),
    row('as_ofa', "Other financial assets as % of net revenue", hf('B', lambda c: "=%s/%s" % (X(BS, 'ofa', c), X(RM, 'c_tr', c))), [0.15, 0.15, 0.15, 0.15], P1),
    row('as_onfa', "Other non-financial assets as % of net revenue", hf('B', lambda c: "=%s/%s" % (X(BS, 'onfa', c), X(RM, 'c_tr', c))), [0.03, 0.03, 0.03, 0.03], P1),
    row('as_onfl', "Other non-financial liabilities as % of net revenue", hf('B', lambda c: "=%s/%s" % (X(BS, 'onfl', c), X(RM, 'c_tr', c))), [0.055, 0.055, 0.055, 0.055], P1),
    row('as_cta_g', "Current tax assets growth", None, [0.20, 0.10, 0.10, 0.10], P1),
    row('as_capex', "Capex incl. right-of-use additions as % of net revenue", None, [0.045, 0.033, 0.033, 0.033], P1),
    row('as_cx_ppe', "Share of capex into PPE (rest into intangibles)", None, [0.85, 0.85, 0.85, 0.85], P1),
    row('as_d_ppe', "Depreciation rate on opening PPE (incl. right-of-use)", None, [0.45, 0.45, 0.45, 0.45], P1),
    row('as_d_int', "Amortisation rate on opening intangibles", None, [0.40, 0.40, 0.40, 0.40], P1),
]

# ------------------------------------------------------------------ P&L ----
def st(key, label, vals, **kw): return row(key, label, vals, None, kw.pop('fmt', N1), **kw)
def mg(key, label, rmkey, **kw): return row(key, label, link(RM, rmkey), link(RM, rmkey), N0, **kw)
pl_rows = [
    sec("A. MANAGEMENT P&L (company format: revenue net of finance cost and variable business expense)"),
    mg('wm', "Wealth Management", 'c_wm', ind=1), mg('am', "Asset Management", 'c_am', ind=1),
    mg('asv', "Asset Services", 'c_as', ind=1), mg('cm', "Capital Markets", 'c_cm', ind=1), mg('oth', "Corporate / eliminations", 'c_oth', ind=1),
    row('rev', "Total net revenue", keys(PL, ['wm', 'am', 'asv', 'cm', 'oth']), keys(PL, ['wm', 'am', 'asv', 'cm', 'oth']), N0, bold=True),
    mg('emp', "Employee costs", 'c_emp', ind=1), mg('opx', "Operating expenses", 'c_opx', ind=1), mg('cost', "Total costs", 'c_cost', bold=True),
    row('oppbt', "Operating PBT", lambda c: "=%s-%s" % (L('rev', c), L('cost', c)), lambda c: "=%s-%s" % (L('rev', c), L('cost', c)), N0, bold=True),
    row('assoc', "Share of profit of associate and joint venture", [1.00, 0.95, 2.15, 7.38, 13.82], inp('as_assoc'), N1, ind=1),
    row('oppat', "Operating PAT (history as reported)", [292, 368, 597, 986, 1049], lambda c: "=%s*(1-%s)+%s" % (L('oppbt', c), X(A, 'as_tax', c), L('assoc', c)), N0, bold=True,
        note="Before exceptional items, after associate / JV profit and minority interest"),
    row('exc', "Exceptional items, pre-tax (gain + / charge -)", [631.63, 0, 0, 0, 0], lambda c: "=-" + X(A, 'as_exc', c), N1,
        note="FY22: reversal of provisions on associate / subsidiary investments"),
    row('bridge', "Basis differences (statutory PBT - management lines)", lambda c: "=%s-%s-%s-%s" % (L('pbt', c), L('oppbt', c), L('assoc', c), L('exc', c)), [0, 0, 0, 0], N1,
        note="History: management revenue is regrouped / recast by the company, so it does not tie exactly"),
    row('pbt', "Profit before tax", [935.46, 406.09, 812.00, 1318.30, 1384.97], lambda c: "=%s+%s+%s+%s" % (L('oppbt', c), L('assoc', c), L('exc', c), L('bridge', c)), N1, bold=True),
    row('tax', "Tax expense", [78.06, 101.03, 187.16, 333.24, 344.71], lambda c: "=(%s-%s)*%s" % (L('pbt', c), L('assoc', c), X(A, 'as_tax', c)), N1),
    row('pat', "Profit after tax (statutory)", lambda c: "=%s-%s" % (L('pbt', c), L('tax', c)), lambda c: "=%s-%s" % (L('pbt', c), L('tax', c)), N1, bold=True),
    row('tax_rate', "  Effective tax rate (excl. associate share)", from_('C', lambda c: "=%s/(%s-%s)" % (L('tax', c), L('pbt', c), L('assoc', c))), lambda c: "=%s/(%s-%s)" % (L('tax', c), L('pbt', c), L('assoc', c)), P1),
    blank(),
    sec("B. PER SHARE AND DIVIDEND (face value Rs 2; history restated for the FY26 1:5 split)"),
    row('sh_close', "Closing shares (Cr)", [17.53, 17.53, 17.65, 17.99, 18.21], lambda c: "=%s+%s" % (prv('sh_close', c), X(A, 'as_newsh', c)), N2,
        note="FY22 shown on the post-conversion share count (CCPS converted in FY23)"),
    row('sh_avg', "Average shares (Cr)", lambda c: "=%s" % L('sh_close', c) if c == 'B' else "=" + avg_('sh_close', c), lambda c: "=" + avg_('sh_close', c), N2),
    row('eps', "EPS (Rs)", ratio('pat', 'sh_avg'), ratio('pat', 'sh_avg'), N2, bold=True),
    row('op_eps', "Operating EPS (Rs)", ratio('oppat', 'sh_avg'), ratio('oppat', 'sh_avg'), N2),
    row('eps_rep', "EPS - basic as reported, FV Rs 2 equivalent (memo)", [None, 18.41, 35.59, 55.33, 57.59], None, N2),
    row('dps', "Dividend paid per share in year (Rs)", ratio('div', 'sh_avg'), ratio('div', 'sh_avg'), N2),
    row('div', "Dividends paid (Rs Cr)", [0, 0, 0, 513.93, 501.17], lambda c: "=%s*%s" % (L('pat', c), X(A, 'as_payout', c)), N1),
    row('payout', "Payout ratio (paid / PAT)", ratio('div', 'pat'), ratio('div', 'pat'), P1),
    row('bvps', "Book value per share (Rs)", lambda c: "=%s/%s" % (X(BS, 'eq_own', c), L('sh_close', c)), lambda c: "=%s/%s" % (X(BS, 'eq_own', c), L('sh_close', c)), N1),
    blank(),
    sec("C. GROWTH (YoY)"),
    row('g_rev', "Net revenue", from_('C', lambda c: g(PL, 'rev', c)), lambda c: g(PL, 'rev', c), P1),
    row('g_cost', "Total costs", from_('C', lambda c: g(PL, 'cost', c)), lambda c: g(PL, 'cost', c), P1),
    row('g_oppbt', "Operating PBT", from_('C', lambda c: g(PL, 'oppbt', c)), lambda c: g(PL, 'oppbt', c), P1),
    row('g_oppat', "Operating PAT", from_('C', lambda c: g(PL, 'oppat', c)), lambda c: g(PL, 'oppat', c), P1),
    row('g_pat', "PAT (statutory)", from_('C', lambda c: g(PL, 'pat', c)), lambda c: g(PL, 'pat', c), P1),
    blank(),
    sec("D. STATUTORY CONSOLIDATED P&L (history only; forecast is built on the management P&L above)"),
    st('s_int', "Interest income", [512.01, 660.67, 1114.34, 1718.02, 1967.80]),
    st('s_fee', "Fees and commission income", [1055.20, 1322.95, 1738.45, 2139.54, 2283.52]),
    st('s_div', "Dividend income", [1.05, 0.83, 0.91, 0.37, 1.75]),
    st('s_fv', "Net gain on fair value changes", [204.93, 230.27, 257.83, 300.33, 377.62]),
    st('s_dem', "Net income pertaining to demerged undertaking", [0, 0, 44.28, 0, 0]),
    row('s_rev', "Total revenue from operations", keys(PL, ['s_int', 's_fee', 's_div', 's_fv', 's_dem']), None, N1, bold=True),
    st('s_oi', "Other income", [10.12, 15.68, 1.91, 11.04, 18.96]),
    row('s_ti', "Total income", keys(PL, ['s_rev', 's_oi']), None, N1, bold=True),
    st('s_fin', "Finance costs", [277.91, 396.41, 619.75, 821.96, 976.67]),
    st('s_fexp', "Fees and commission expense (inside other expenses before FY24)", [0, 0, 268.85, 294.20, 358.99]),
    st('s_emp', "Employee benefits expense", [600.40, 728.70, 890.96, 1165.97, 1261.82]),
    st('s_imp', "Impairment on financial instruments", [5.80, 8.24, 39.98, 18.41, 12.67]),
    st('s_da', "Depreciation, amortisation and impairment", [71.32, 88.58, 136.42, 94.37, 112.51]),
    st('s_oth', "Other expenses", [525.41, 603.32, 391.91, 463.47, 555.84]),
    row('s_exp', "Total expenses", keys(PL, ['s_fin', 's_fexp', 's_emp', 's_imp', 's_da', 's_oth']), None, N1, bold=True),
    row('s_pbt', "Profit before tax (incl. associate / JV and exceptional)", lambda c: "=%s-%s+%s+%s" % (L('s_ti', c), L('s_exp', c), L('assoc', c), L('exc', c)), None, N1, bold=True),
    st('s_disc', "Profit before tax from discontinued operations", [0.35, 0, 0, 0, 0]),
    row('s_chk', "  Check: statutory PBT - PBT above (should be c.0)", lambda c: "=ROUND(%s+%s-%s,0)" % (L('s_pbt', c), L('s_disc', c), L('pbt', c)), None, N0),
]

# ------------------------------------------------------------------ Balance Sheet ----
def bsr(key, label, vals, fc, **kw): return row(key, label, vals, fc, kw.pop('fmt', N1), **kw)
def flat(key): return lambda c: "=" + prv(key, c)
def pct_rev(a): return lambda c: "=%s*%s" % (X(A, a, c), X(RM, 'c_tr', c))
ASSET_FIN = ['cash', 'bank', 'dera', 'shft', 'tr', 'loans', 'inv', 'ofa']
ASSET_NF = ['cta', 'dta', 'ip', 'ppe', 'cwip', 'gw', 'oint', 'onfa']
LIAB_F = ['derl', 'tp', 'dsec', 'borr', 'subl', 'ofl']
LIAB_NF = ['ctl', 'dtl', 'prov', 'onfl']
EQ = ['sc', 'instr', 'oe']
bs_rows = [
    sec("ASSETS"),
    bsr('cash', "Cash and cash equivalents", [1000.50, 788.20, 366.55, 532.58, 580.98], lambda c: "=%s*%s" % (X(A, 'as_cash', c), prv('ta', c)), ind=1),
    bsr('bank', "Bank balances other than cash (largely client collateral)", [3751.18, 4539.65, 12246.73, 19702.82, 21390.14], lambda c: "=%s*%s" % (X(A, 'as_bank', c), X(RM, 'as_ca', c)), ind=1),
    bsr('dera', "Derivative financial instruments", [212.65, 612.70, 343.51, 294.79, 619.28], flat('dera'), ind=1),
    bsr('shft', "Securities held for trading", [889.58, 1309.96, 737.08, 1433.89, 1701.99], grow('shft', 'as_shft'), ind=1),
    bsr('tr', "Trade receivables", [892.44, 890.03, 639.31, 749.81, 997.29], pct_rev('as_tr'), ind=1),
    bsr('loans', "Loans", [2953.06, 3553.34, 4880.45, 4600.34, 7659.86], grow('loans', 'as_loan'), ind=1),
    bsr('inv', "Investments", [70.20, 169.67, 170.25, 220.75, 358.24], grow('inv', 'as_inv_g'), ind=1),
    bsr('ofa', "Other financial assets", [430.39, 365.13, 529.16, 389.75, 685.77], pct_rev('as_ofa'), ind=1),
    row('fa', "Total financial assets", keys(BS, ASSET_FIN), keys(BS, ASSET_FIN), N1, bold=True),
    bsr('cta', "Current tax assets (net)", [74.03, 57.08, 64.92, 55.80, 86.28], grow('cta', 'as_cta_g'), ind=1),
    bsr('dta', "Deferred tax assets (net)", [0.87, 0.55, 35.46, 30.07, 30.07], flat('dta'), ind=1),
    bsr('ip', "Investment property", [15.51, 14.73, 11.40, 40.28, 37.82], flat('ip'), ind=1),
    bsr('ppe', "Property, plant and equipment (incl. right-of-use)", [163.16, 229.03, 219.24, 221.43, 210.81],
        lambda c: "=%s*(1-%s)+%s*(-%s)" % (prv('ppe', c), X(A, 'as_d_ppe', c), X(A, 'as_cx_ppe', c), X(CF, 'capex', c)), ind=1),
    bsr('cwip', "Capital WIP and intangibles under development", [17.76, 25.09, 7.68, 5.14, 8.86], flat('cwip'), ind=1),
    bsr('gw', "Goodwill", [0, 9.96, 14.40, 9.96, 0], flat('gw'), ind=1),
    bsr('oint', "Other intangible assets", [40.09, 30.25, 44.79, 40.07, 31.57],
        lambda c: "=%s*(1-%s)+(1-%s)*(-%s)" % (prv('oint', c), X(A, 'as_d_int', c), X(A, 'as_cx_ppe', c), X(CF, 'capex', c)), ind=1),
    bsr('onfa', "Other non-financial assets", [86.83, 120.32, 76.02, 60.15, 92.31], pct_rev('as_onfa'), ind=1),
    row('nfa', "Total non-financial assets", keys(BS, ASSET_NF), keys(BS, ASSET_NF), N1, bold=True),
    row('ta', "TOTAL ASSETS", keys(BS, ['fa', 'nfa']), keys(BS, ['fa', 'nfa']), N1, bold=True),
    blank(),
    sec("LIABILITIES AND EQUITY"),
    bsr('derl', "Derivative financial instruments", [65.33, 109.00, 138.79, 68.74, 97.18], flat('derl'), ind=1),
    bsr('tp', "Trade payables", [1637.86, 1756.59, 3670.07, 6043.52, 2331.08], lambda c: "=%s*%s" % (X(A, 'as_tp', c), L('bank', c)), ind=1),
    bsr('dsec', "Debt securities", [3202.74, 4655.20, 5626.47, 6729.69, 10541.90], lambda c: "=%s-%s-%s" % (L('debt', c), L('borr', c), L('subl', c)), ind=1),
    bsr('borr', "Borrowings (other than debt securities)", [330.87, 742.77, 1119.23, 1109.14, 1001.62], flat('borr'), ind=1),
    bsr('subl', "Subordinated liabilities", [15.34, 15.18, 0, 0, 0], flat('subl'), ind=1),
    bsr('ofl', "Other financial liabilities (client margins, lease liabilities, payables)", [3331.11, 3054.82, 6728.88, 10697.33, 16121.54], lambda c: "=%s*%s" % (X(A, 'as_ofl', c), L('bank', c)), ind=1),
    row('fl', "Total financial liabilities", keys(BS, LIAB_F), keys(BS, LIAB_F), N1, bold=True),
    bsr('ctl', "Current tax liabilities (net)", [9.17, 20.09, 39.67, 34.35, 70.21], flat('ctl'), ind=1),
    bsr('dtl', "Deferred tax liabilities (net)", [0, 0, 0.01, 0.09, 0.08], flat('dtl'), ind=1),
    bsr('prov', "Provisions", [14.90, 12.08, 14.39, 20.08, 33.42], flat('prov'), ind=1),
    bsr('onfl', "Other non-financial liabilities", [78.08, 91.16, 150.58, 191.58, 171.09], pct_rev('as_onfl'), ind=1),
    row('nfl', "Total non-financial liabilities", keys(BS, LIAB_NF), keys(BS, LIAB_NF), N1, bold=True),
    bsr('sc', "Equity share capital", [17.17, 35.06, 35.31, 35.97, 36.41], lambda c: "=%s+2*%s" % (prv('sc', c), X(A, 'as_newsh', c)), ind=1),
    bsr('instr', "Instruments entirely equity in nature (CCPS)", [2243.99, 0, 0, 0, 0], flat('instr'), ind=1),
    bsr('oe', "Other equity", [-348.31, 2219.19, 2859.47, 3454.17, 4084.53],
        lambda c: "=%s+%s-%s+%s+%s-2*%s" % (prv('oe', c), X(PL, 'pat', c), X(PL, 'div', c), X(A, 'as_esop', c), X(A, 'as_issue', c), X(A, 'as_newsh', c)), ind=1),
    row('eq_own', "Equity attributable to owners", keys(BS, EQ), keys(BS, EQ), N1, bold=True),
    bsr('nci', "Non-controlling interest", [0, 4.56, 4.08, 2.97, 2.21], [0, 0, 0, 0], ind=1, note="Minority (Pickright 26%) bought out in H1FY27"),
    row('equity', "Total equity", keys(BS, ['eq_own', 'nci']), keys(BS, ['eq_own', 'nci']), N1, bold=True),
    row('tle', "TOTAL LIABILITIES AND EQUITY", keys(BS, ['fl', 'nfl', 'equity']), keys(BS, ['fl', 'nfl', 'equity']), N1, bold=True),
    row('chk', "  Check: assets - liabilities and equity (should be 0)", lambda c: "=ROUND(%s-%s,1)" % (L('ta', c), L('tle', c)), lambda c: "=ROUND(%s-%s,1)" % (L('ta', c), L('tle', c)), N1),
    blank(),
    sec("MEMO"),
    row('debt', "Total debt (debt securities + borrowings + subordinated)", keys(BS, ['dsec', 'borr', 'subl']),
        lambda c: "=%s-(%s)" % (L('ta', c), "+".join(L(k, c) for k in ['derl', 'tp', 'ofl', 'nfl', 'equity'])), N1, bold=True, note="Forecast: balancing figure (plug)"),
    row('nd', "Debt less cash (excl. client bank balances)", lambda c: "=%s-%s" % (L('debt', c), L('cash', c)), lambda c: "=%s-%s" % (L('debt', c), L('cash', c)), N1),
]

# ------------------------------------------------------------------ Cash Flow ----
def d_(key, c): return "(%s-%s)" % (X(BS, key, c), X(BS, key, prev(c)))
PBT_H = [935.46, 406.09, 812.00, 1318.30, 1384.97]
DA_H = [71.32, 88.58, 138.01, 97.03, 115.60]
ESOP_H = [10.58, 23.31, 24.53, 31.61, 29.16]
LOAN_H = [-1472.90, -601.13, -1314.11, 279.51, -3068.71]
TAX_H = [-69.00, -72.85, -207.68, -323.21, -338.13]
CFO_H = [-1425.25, -1864.91, -1658.45, -372.60, -3013.53]
cf_rows = [
    sec("A. OPERATING ACTIVITIES"),
    row('pbt', "Profit before tax", PBT_H, link(PL, 'pbt'), N1),
    row('da', "Depreciation and amortisation", DA_H, lambda c: "=%s*%s+%s*%s" % (X(A, 'as_d_ppe', c), X(BS, 'ppe', prev(c)), X(A, 'as_d_int', c), X(BS, 'oint', prev(c))), N1),
    row('esop', "Share-based payment expense", ESOP_H, inp('as_esop'), N1),
    row('wc', "Working-capital and other changes (history: balancing line)",
        [round(CFO_H[i] - PBT_H[i] - DA_H[i] - ESOP_H[i] - LOAN_H[i] - TAX_H[i], 2) for i in range(5)],
        lambda c: "=" + "".join("-" + d_(k, c) for k in ['bank', 'dera', 'shft', 'tr', 'ofa', 'dta', 'onfa', 'cwip']) + "".join("+" + d_(k, c) for k in ['derl', 'tp', 'ofl', 'onfl', 'prov', 'dtl']), N1),
    row('loans', "Increase in loans", LOAN_H, lambda c: "=-" + d_('loans', c), N1),
    row('taxp', "Income tax paid", TAX_H, lambda c: "=-%s-%s+%s" % (X(PL, 'tax', c), d_('cta', c), d_('ctl', c)), N1),
    row('cfo', "NET CASH FROM OPERATING ACTIVITIES", keys(CF, ['pbt', 'da', 'esop', 'wc', 'loans', 'taxp']), keys(CF, ['pbt', 'da', 'esop', 'wc', 'loans', 'taxp']), N1, bold=True),
    blank(),
    sec("B. INVESTING ACTIVITIES"),
    row('capex', "Capex (PPE, intangibles)", None, lambda c: "=-%s*%s" % (X(A, 'as_capex', c), X(RM, 'c_tr', c)), N1),
    row('invs', "Net (purchase) / sale of investments and other", None, lambda c: "=-%s-%s-%s" % (d_('inv', c), d_('ip', c), d_('gw', c)), N1),
    row('cfi', "NET CASH FROM INVESTING ACTIVITIES", [-82.18, -177.24, -79.78, -63.72, -127.65], keys(CF, ['capex', 'invs']), N1, bold=True),
    blank(),
    sec("C. FINANCING ACTIVITIES"),
    row('shiss', "Proceeds from share issue (ESOP / ESAR)", None, inp('as_issue'), N1),
    row('divp', "Dividends paid", None, lambda c: "=-" + X(PL, 'div', c), N1),
    row('borrn', "Net debt raised / (repaid)", None, lambda c: "=" + d_('debt', c), N1),
    row('nciz', "Minority buyout", None, lambda c: "=" + d_('nci', c), N1),
    row('cff', "NET CASH FROM FINANCING ACTIVITIES", [2138.52, 1825.16, 1315.83, 600.53, 3181.11], keys(CF, ['shiss', 'divp', 'borrn', 'nciz']), N1, bold=True),
    blank(),
    row('fx', "Exchange-rate effect and other", [1.67, 4.69, 0.75, 1.82, 8.47], [0, 0, 0, 0], N1),
    row('net', "NET CHANGE IN CASH", keys(CF, ['cfo', 'cfi', 'cff', 'fx']), keys(CF, ['cfo', 'cfi', 'cff', 'fx']), N1, bold=True),
    row('open', "Opening cash", [367.74, 1000.50, 788.20, 366.55, 532.58], lambda c: "=" + L('close', prev(c)), N1),
    row('close', "Closing cash", lambda c: "=%s+%s" % (L('open', c), L('net', c)), lambda c: "=%s+%s" % (L('open', c), L('net', c)), N1, bold=True),
    row('chk', "  Check: closing cash - balance-sheet cash (should be 0)", lambda c: "=ROUND(%s-%s,0)" % (L('close', c), X(BS, 'cash', c)), lambda c: "=ROUND(%s-%s,0)" % (L('close', c), X(BS, 'cash', c)), N0),
    blank(),
    text("History: reported totals (CFO / CFI / CFF) from annual reports. Forecast: indirect method from balance-sheet movements; debt is the plug."),
]

# ------------------------------------------------------------------ Ratios ----
def avg2(sheet, key, c): return "AVERAGE(%s,%s)" % (X(sheet, key, prev(c)), X(sheet, key, c))
def rr(key, label, a_s, a, b_s, b, fmt=P1, **kw):
    f = lambda c: "=%s/%s" % (X(a_s, a, c), X(b_s, b, c)); return row(key, label, f, f, fmt, **kw)
def ret(key, label, num, den, fmt=P1, **kw):
    f = lambda c: "=%s/%s" % (X(PL, num, c), avg2(BS, den, c)); return row(key, label, from_('C', f), f, fmt, **kw)
def val(key, label, tmpl, fmt, **kw):
    f = lambda c: "=IF(%s=0,\"\",%s)" % (X(A, 'cmp', 'B'), tmpl(c)); return row(key, label, f, f, fmt, **kw)
def gr(key, label, sheet, k):
    f = link(sheet, k); return row(key, label, from_('C', f), f, P1)
CMP = "'Assumptions'!B7"
rt_rows = [
    sec("A. GROWTH"),
    gr('g_ca', "Total client assets", RM, 't_ca_g'),
    gr('g_rev', "Net revenue", PL, 'g_rev'),
    gr('g_op', "Operating PAT", PL, 'g_oppat'),
    gr('g_pat', "PAT (statutory)", PL, 'g_pat'),
    blank(),
    sec("B. REVENUE MIX AND YIELD"),
    rr('mix_wm', "Wealth Management share of net revenue", PL, 'wm', PL, 'rev'),
    rr('mix_as', "Asset Services share", PL, 'asv', PL, 'rev'),
    rr('mix_cm', "Capital Markets share", PL, 'cm', PL, 'rev'),
    row('yld', "Net revenue / average client assets", from_('C', lambda c: "=%s/%s" % (X(PL, 'rev', c), avg2(RM, 't_ca', c))), lambda c: "=%s/%s" % (X(PL, 'rev', c), avg2(RM, 't_ca', c)), P2),
    blank(),
    sec("C. COST AND MARGINS"),
    rr('cti', "Cost / income", PL, 'cost', PL, 'rev'),
    rr('opm', "Operating PBT margin", PL, 'oppbt', PL, 'rev'),
    rr('patm', "PAT / net revenue", PL, 'pat', PL, 'rev'),
    blank(),
    sec("D. RETURNS"),
    ret('roe', "Return on average equity (statutory PAT)", 'pat', 'eq_own'),
    ret('oproe', "Operating RoE (operating PAT)", 'oppat', 'eq_own'),
    row('rep_roe', "RoE as reported by company (memo)", [0.166, 0.178, 0.236, 0.315, 0.281], None, P1, note="H1FY27 29.2%"),
    ret('roa', "Return on average assets", 'pat', 'ta', P2, note="Assets include client collateral, so RoA is structurally low"),
    blank(),
    sec("E. LEVERAGE"),
    rr('de', "Debt / equity (x)", BS, 'debt', BS, 'equity', X2, note="Company comfort c.2.5x (2.9x at Sep-26)"),
    rr('lev', "Total assets / equity (x)", BS, 'ta', BS, 'equity', X2),
    row('loan_debt', "Loans + trading securities + investments / debt (x)",
        lambda c: "=(%s+%s+%s)/%s" % (X(BS, 'loans', c), X(BS, 'shft', c), X(BS, 'inv', c), X(BS, 'debt', c)),
        lambda c: "=(%s+%s+%s)/%s" % (X(BS, 'loans', c), X(BS, 'shft', c), X(BS, 'inv', c), X(BS, 'debt', c)), X2),
    blank(),
    sec("F. PER SHARE AND VALUATION (at CMP in Assumptions!B7)"),
    row('eps', "EPS (Rs)", link(PL, 'eps'), link(PL, 'eps'), N2),
    row('op_eps', "Operating EPS (Rs)", link(PL, 'op_eps'), link(PL, 'op_eps'), N2),
    row('bvps', "Book value per share (Rs)", link(PL, 'bvps'), link(PL, 'bvps'), N1),
    row('dps', "Dividend per share paid in year (Rs)", link(PL, 'dps'), link(PL, 'dps'), N2),
    val('pe', "P/E (x) on year's operating EPS", lambda c: "%s/%s" % (CMP, L('op_eps', c)), X2),
    val('pb', "P/BV (x)", lambda c: "%s/%s" % (CMP, L('bvps', c)), X2),
    val('dy', "Dividend yield", lambda c: "%s/%s" % (L('dps', c), CMP), P1),
    val('mcap', "Market cap at CMP on closing shares (Rs Cr)", lambda c: "%s*%s" % (CMP, X(PL, 'sh_close', c)), N0),
    val('mcap_ca', "Market cap / total client assets", lambda c: "%s/%s" % (L('mcap', c), X(RM, 't_ca', c)), P2),
]

# ------------------------------------------------------------------ Quarterly ----
QC = ['B', 'C', 'D', 'E', 'F', 'G']
QL = ['Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'Q2FY27']
nd = None
QROWS = [
    ('sec', "A. MANAGEMENT P&L (company format)"),
    ('wm_w', "  Nuvama Wealth", [222, 241, 247, 250, 250, 275]),
    ('wm_p', "  Nuvama Private", [155, 197, 182, 224, 198, 226]),
    ('wm', "Wealth Management", [377, 438, 430, 474, 447, 501]),
    ('am', "Asset Management", [18, 14, 15, 10, 22, 15]),
    ('asv', "Asset Services", [193, 160, 172, 209, 259, 245]),
    ('cm', "Capital Markets", [179, 161, 138, 135, 182, 175]),
    ('rev', "Total net revenue (reported)", [770, 772, 755, 825, 909, 937]),
    ('emp', "Employee costs", [316, 322, 296, 342, 371, 382]),
    ('opx', "Operating expenses", [106, 115, 107, 136, 131, 125]),
    ('cost', "Total costs", [421, 437, 404, 478, 501, 507]),
    ('oppbt', "Operating PBT", [349, 335, 351, 347, 408, 430]),
    ('oppat', "Operating PAT", [264, 254, 262, 269, 306, 319]),
    ('excp', "Exceptional charge (post tax)", [0, 0, 8, 0, 0, 16]),
    ('patm', "PAT (management)", [264, 254, 254, 269, 306, 304]),
    ('blank', ""),
    ('sec', "B. STATUTORY CONSOLIDATED RESULTS"),
    ('s_fee', "Fees and commission income", [527.94, 563.62, 548.32, 643.64, 577.53, 616.75]),
    ('s_int', "Interest income", [504.32, 434.95, 473.72, 554.81, 624.66, 653.10]),
    ('s_ti', "Total income", [1124.61, 1137.93, 1105.98, 1281.13, 1381.96, 1367.56]),
    ('s_fin', "Finance costs", [240.07, 236.58, 242.40, 257.62, 294.97, 294.79]),
    ('s_pbt', "Profit before tax", [350.72, 339.23, 339.98, 355.04, 410.52, 410.31]),
    ('s_pat', "Net profit", [263.87, 253.98, 253.62, 268.79, 305.64, 303.48]),
    ('s_eps', "EPS - basic, FV Rs 2 (Rs)", [14.67, 14.11, 14.02, 14.79, 16.78, 16.54]),
    ('blank', ""),
    ('sec', "C. CLIENT ASSETS (Rs Cr; n.d. = only a US-dollar deck in the folder for that quarter)"),
    ('k_w', "Nuvama Wealth client assets", [nd, 107769, nd, 107110, nd, 129177]),
    ('k_wm', "  of which MPIS", [nd, 34935, nd, 39227, nd, 45996]),
    ('k_wl', "  of which loan book", [nd, 3980, nd, 4932, nd, 6360]),
    ('k_p', "Nuvama Private client assets", [nd, 210805, nd, 206677, nd, 241952]),
    ('k_pa', "  of which ARR-earning assets", [nd, 50621, nd, 54021, nd, 62862]),
    ('k_am', "Asset Management AUM", [nd, 11878, nd, 12807, nd, 12000]),
    ('k_as', "Assets under clearing and custody", [nd, nd, nd, 125954, nd, 163835]),
    ('blank', ""),
    ('sec', "D. RATIOS"),
    ('r_cti', "Cost / income", "={c}{cost}/{c}{rev}", P1),
    ('r_opm', "Operating PBT margin", "={c}{oppbt}/{c}{rev}", P1),
    ('r_wm', "Wealth Management share of revenue", "={c}{wm}/{c}{rev}", P1),
    ('r_fin', "Finance cost / total income (statutory)", "={c}{s_fin}/{c}{s_ti}", P1),
    ('r_roe', "Return on equity (reported)", [0.303, 0.277, 0.274, 0.274, 0.295, 0.289], P1),
]
def write_quarterly():
    ws = wb.create_sheet(QT)
    ws['A1'] = "Nuvama Wealth Management Ltd"; ws['A1'].font = F_TITLE
    ws['A2'] = "Quarterly results, Q1FY26-Q2FY27 (consolidated, Rs Cr)"; ws['A2'].font = F_NOTE
    ws['A3'] = "Sources: rupee decks Q4FY26 and Q2FY27, quarterly results. Q1FY26 segments = H1FY26 less Q2FY26. Blue = input, black = formula."; ws['A3'].font = F_NOTE
    ws['A5'] = "Particulars"
    for c, l in zip(QC, QL): ws[c + '5'] = l
    for c in ['A'] + QC:
        ws[c + '5'].font = Font(bold=True, color="FFFFFF"); ws[c + '5'].fill = FILL_SEC
        ws[c + '5'].alignment = Alignment(horizontal='left' if c == 'A' else 'center')
    ws.column_dimensions['A'].width = 56
    for c in QC: ws.column_dimensions[c].width = 12
    ws.freeze_panes = 'B6'
    pos = {q[0]: 6 + i for i, q in enumerate(QROWS)}
    bold = {'wm', 'rev', 'cost', 'oppbt', 'oppat', 'patm', 's_pat'}
    for i, q in enumerate(QROWS):
        r = 6 + i
        if q[0] == 'blank': continue
        ws['A%d' % r] = q[1]
        if q[0] == 'sec':
            for c in ['A'] + QC:
                ws['%s%d' % (c, r)].fill = FILL_SUB; ws['%s%d' % (c, r)].font = F_BOLD
            continue
        vals = q[2]; fmt = q[3] if len(q) > 3 else (N2 if q[0] == 's_eps' else N0)
        if q[0] in bold: ws['A%d' % r].font = F_BOLD
        for j, c in enumerate(QC):
            cl = ws['%s%d' % (c, r)]
            if isinstance(vals, str):
                cl.value = vals.format(c=c, **pos); cl.font = Font(bold=q[0] in bold)
            elif vals[j] is None:
                cl.value = "n.d."; cl.alignment = Alignment(horizontal='right'); cl.font = F_NOTE; continue
            else:
                cl.value = vals[j]; cl.font = Font(bold=q[0] in bold, color=BLUE)
            cl.number_format = fmt
    r = 6 + len(QROWS) + 1
    def line(label, formula, fmt=N0):
        nonlocal r
        ws['A%d' % r] = label; ws['G%d' % r] = formula; ws['G%d' % r].number_format = fmt; r += 1
    def head(label):
        nonlocal r
        ws['A%d' % r] = label; ws['A%d' % r].font = F_BOLD; r += 1
    head("E. GROWTH AND TRACKING")
    line("Net revenue growth, Q2FY27 YoY", "=G{0}/C{0}-1".format(pos['rev']), P1)
    line("Operating PAT growth, Q2FY27 YoY", "=G{0}/C{0}-1".format(pos['oppat']), P1)
    line("Operating PAT growth, H1FY27 YoY", "=(F{0}+G{0})/(B{0}+C{0})-1".format(pos['oppat']), P1)
    line("H1FY27 net revenue", "=F{0}+G{0}".format(pos['rev']))
    line("H1FY27 net revenue as % of FY27E", "=(F%d+G%d)/'P&L'!G%d" % (pos['rev'], pos['rev'], R(PL, 'rev')), P1)
    line("H1FY27 operating PAT", "=F{0}+G{0}".format(pos['oppat']))
    line("H1FY27 operating PAT as % of FY27E", "=(F%d+G%d)/'P&L'!G%d" % (pos['oppat'], pos['oppat'], R(PL, 'oppat')), P1)
    line("Check: FY26 quarters' net revenue less FY26 annual", "=SUM(B%d:E%d)-'P&L'!F%d" % (pos['rev'], pos['rev'], R(PL, 'rev')))
    line("Check: FY26 quarters' net profit less FY26 annual", "=ROUND(SUM(B%d:E%d)-'P&L'!F%d,1)" % (pos['s_pat'], pos['s_pat'], R(PL, 'pat')), N1)
    r += 1
    head("F. BALANCE SHEET AT 30-SEP-2026 (reported)")
    top = r
    for lab, v in [("Total assets", 36210.80), ("Loans", 9595.54), ("Bank balances other than cash", 21400.99),
                   ("Debt securities + borrowings + subordinated", 13248.08), ("Total equity", 4552.65)]:
        ws['A%d' % r] = lab; ws['G%d' % r] = v; ws['G%d' % r].number_format = N0; ws['G%d' % r].font = Font(color=BLUE); r += 1
    line("Debt / equity (x)", "=G%d/G%d" % (top + 3, top + 4), X2)

# ------------------------------------------------------------------ Notes ----
NOTES = [
 "Nuvama Wealth Management Ltd - model notes",
 "",
 "STRUCTURE",
 "Tabs: Assumptions (all forecast inputs) -> Revenue Model (by business) -> P&L (management format; statutory history below) -> Balance Sheet -> Cash Flow -> Ratios; Quarterly holds Q1FY26-Q2FY27. Same layout as the 360 ONE WAM model.",
 "Not the lender (NIM / credit cost) pattern. Nuvama Wealth = client assets x revenue yield; Nuvama Private = ARR assets x ARR yield + transactional revenue; Asset Management = fee-paying AUM x fee yield; Asset Services = client assets x yield; Capital Markets = growth rate.",
 "",
 "BASIS",
 "Consolidated. Management revenue is net of finance cost and variable business expense (company definition); statutory total income FY26 Rs 4,650 Cr vs management Rs 3,122 Cr. The P&L bridge row shows the difference at PBT level.",
 "History: FY22A from the AR2023 comparatives (that annual report is a scan - figures read off the page images), FY23 from AR2024, FY24 from AR2025, FY25-FY26 from AR2026. FY22 statutory PAT includes a Rs 632 Cr write-back; use operating PAT for trend.",
 "FY22-FY24 total costs are revenue x published cost-to-income (70% / 69% / 62%), so operating PBT for those years is approximate.",
 "Share counts and DPS restated to face value Rs 2 (1:5 split in FY26).",
 "",
 "FORECAST LOGIC (FY27E-FY30E)",
 "Anchored on H1FY27 actuals and the 9-Nov-2026 earnings call: Private ARR net new money guided at 22-25% of opening a year; Asset Services growth c.20%; FY27 opex c.Rs 550 Cr; ESAR charge c.Rs 45 Cr in FY27; transactional revenue run-rate Rs 80-90 Cr a quarter in Private.",
 "Balance sheet: client bank balances follow assets under clearing and are largely matched by client-margin liabilities; debt is the plug. Debt / equity is the sanity check against the c.2.5x comfort level.",
 "Dividend: no H1FY27 interim declared; policy under review (payout may fall to conserve capital for the loan book). Model: FY27E cash dividend = the May-2026 final only, then 25-30%.",
 "",
 "RISKS AND WATCH ITEMS (not modelled)",
 "1) Anugrah (Rs 460 Cr) and V-Rise (Rs 22 Cr) collateral-liquidation matters: Supreme Court allowed the appeals of Nuvama Clearing Services on 2-Sep-2026 and set aside the SAT and committee orders; closed in the company's favour (Q2FY27 results note).",
 "2) Promoter (PAG) stake sale is the subject of market reports; the company had nothing to disclose on the Q2FY27 call.",
 "3) Asset Services yield depends on cash vs G-sec collateral mix and interest rates; new custodian licences raise competition.",
 "4) Capital Markets revenue is market-linked (FY26 -19%).",
 "",
 "OPEN POINTS",
 "1) CMP Rs 1,733 (BSE, 10-Dec-2026) in Assumptions!B7 - refresh before use. No target price or rating is set.",
 "2) Forecast drivers are analyst judgement except where a guidance note is shown.",
 "3) Q1FY26, Q3FY26 and Q1FY27 client-asset figures shown n.d.",
]
def write_notes():
    ws = wb.create_sheet(NT)
    ws.column_dimensions['A'].width = 160
    for i, t in enumerate(NOTES, 1):
        ws['A%d' % i] = t
        ws['A%d' % i].alignment = Alignment(wrap_text=True, vertical='top')
        if i == 1: ws['A1'].font = F_TITLE
        elif t.isupper() or t.startswith("RISKS"): ws['A%d' % i].font = F_BOLD

define(A, "Assumptions: historical columns show the implied actual; forecast columns are inputs (blue). Change here, everything flows.", as_rows)
define(RM, "Revenue Model: client assets x yield by business, plus costs", rm_rows)
define(PL, "Profit & Loss: management format (primary) with statutory P&L for history", pl_rows)
define(BS, "Balance Sheet (statutory consolidated): debt is the forecast plug", bs_rows)
define(CF, "Cash Flow (statutory consolidated, indirect)", cf_rows)
define(RT, "Ratios and valuation", rt_rows)

old_cmp = None
if os.path.exists(OUT):
    try:
        old_cmp = openpyxl.load_workbook(OUT)[A]['B%d' % R(A, 'cmp')].value
    except Exception as e:
        print("could not read existing file for CMP:", e)

for sh in (A, RM, PL, BS, CF, RT):
    write_sheet(sh)
write_quarterly()
write_notes()
cl = wb[A]['B%d' % R(A, 'cmp')]
cl.value = old_cmp if old_cmp not in (None, '') else 1733
cl.font = Font(color=BLUE); cl.number_format = N2
for ws in wb.worksheets:
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb._sheets = [wb[n] for n in (A, RM, PL, BS, CF, RT, QT, NT)]
wb.save(OUT)
print("saved", OUT)
