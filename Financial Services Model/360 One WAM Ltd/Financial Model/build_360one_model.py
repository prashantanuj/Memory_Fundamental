# -*- coding: utf-8 -*-
"""
360 ONE WAM Ltd - financial model (CONSOLIDATED).  Rs Cr unless stated; FY = Apr-Mar.
Wealth + alternates asset manager (fee-based) - NOT a lender, so the 9-tab NBFC pattern is not used.
Tabs: Assumptions | Revenue Model | P&L | Balance Sheet | Cash Flow | Ratios | Quarterly | Notes
History FY22A-FY26A (FY21 not built: the FY22 annual report PDF is damaged), forecast FY27E-FY30E.
Run:  python -I build_360one_model.py      (rebuilds the whole workbook; CMP in Assumptions is preserved)
"""
import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

OUT = r"D:\AI Work\Financial Services Model\360 One WAM Ltd\Financial Model\360 One WAM Ltd Financial Model.xlsx"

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
    ws['A1'] = "360 ONE WAM Ltd"; ws['A1'].font = F_TITLE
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

# =====================================================================================
# DATA (all from annual reports AR2023-AR2026 and quarterly decks / results)
# =====================================================================================
A = 'Assumptions'; RM = 'Revenue Model'; PL = 'P&L'; BS = 'Balance Sheet'; CF = 'Cash Flow'; RT = 'Ratios'; QT = 'Quarterly'; NT = 'Notes'

# ---------------------------------------------------------------- Revenue Model ----
def sum_keys(sheet, keys):
    return lambda c: "=" + "+".join(L(k, c) for k in keys)

rm_rows = [
    sec("A. WEALTH MANAGEMENT - ARR AUM BUILD (closing, Rs Cr)"),
    row('plus', "360 ONE Plus (DPMS / NDPMS-RIA)", [26600, 29132, 44781, 62212, 85039],
        lambda c: "=%s*(1+%s)" % (L('plus', prev(c)), X(A, 'as_plus_g', c)), N0, ind=1),
    row('dist', "Distribution assets earning trail fees", [51815, 61203, 76960, 91448, 119666],
        lambda c: "=%s*(1+%s)" % (L('dist', prev(c)), X(A, 'as_dist_g', c)), N0, ind=1),
    row('lend', "Lending book (loan against shares)", [4318, 5367, 6430, 8773, 12028],
        lambda c: "=%s*(1+%s)" % (L('lend', prev(c)), X(A, 'as_lend_g', c)), N0, ind=1),
    row('w_arr', "Wealth ARR AUM", sum_keys(RM, ['plus', 'dist', 'lend']), sum_keys(RM, ['plus', 'dist', 'lend']), N0, bold=True),
    row('w_arr_g', "  YoY growth", lambda c: g(RM, 'w_arr', c), lambda c: g(RM, 'w_arr', c), P1),
    row('w_flows', "Wealth ARR net flows (reported)", [21028, 16449, 15714, 22334, 46576], None, N0, ind=1,
        note="FY26 includes acquisition-related flows; organic FY26 net flows were Rs 35,199 Cr (14% of opening AUM)"),
    row('w_mkt', "Implied market / other movement", lambda c: None if prev(c) is None else "=%s-%s-%s" % (L('w_arr', c), L('w_arr', prev(c)), L('w_flows', c)), None, N0, ind=1),
    blank(),
    sec("B. WEALTH MANAGEMENT - ARR REVENUE BUILD"),
    row('plus_avg', "360 ONE Plus - average AUM", [None, None, None, None, 72385], lambda c: "=AVERAGE(%s,%s)" % (L('plus', prev(c)), L('plus', c)), N0, ind=1),
    row('plus_ret', "360 ONE Plus - retention", lambda c: "=%s/%s" % (L('plus_rev', c), L('plus_avg', c)) if c == 'F' else None, lambda c: "=" + X(A, 'as_plus_ret', c), P2, ind=1),
    row('plus_rev', "360 ONE Plus - ARR revenue", [None, None, None, None, 221], lambda c: "=%s*%s" % (L('plus_avg', c), L('plus_ret', c)), N0, ind=1),
    row('dist_avg', "Distribution - average AUM", [None, None, None, None, 116477], lambda c: "=AVERAGE(%s,%s)" % (L('dist', prev(c)), L('dist', c)), N0, ind=1),
    row('dist_ret', "Distribution - retention", lambda c: "=%s/%s" % (L('dist_rev', c), L('dist_avg', c)) if c == 'F' else None, lambda c: "=" + X(A, 'as_dist_ret', c), P2, ind=1),
    row('dist_rev', "Distribution - ARR revenue", [None, None, None, None, 753], lambda c: "=%s*%s" % (L('dist_avg', c), L('dist_ret', c)), N0, ind=1),
    row('lend_avg', "Lending book - average", [None, None, None, None, 9632], lambda c: "=AVERAGE(%s,%s)" % (L('lend', prev(c)), L('lend', c)), N0, ind=1),
    row('lend_ret', "Lending book - net yield (retention)", lambda c: "=%s/%s" % (L('lend_rev', c), L('lend_avg', c)) if c == 'F' else None, lambda c: "=" + X(A, 'as_lend_ret', c), P2, ind=1,
        note="Revenue is net of the finance cost of funding the book (company reports it inside ARR)"),
    row('lend_rev', "Lending book - ARR revenue", [None, None, None, None, 534], lambda c: "=%s*%s" % (L('lend_avg', c), L('lend_ret', c)), N0, ind=1),
    row('w_avg', "Wealth average ARR AUM", [70898, 84697, 108609, 150110, 198494], sum_keys(RM, ['plus_avg', 'dist_avg', 'lend_avg']), N0),
    row('w_arr_rev', "Wealth ARR revenue", [561, 711, 844, 1101, 1507], sum_keys(RM, ['plus_rev', 'dist_rev', 'lend_rev']), N0, bold=True),
    row('w_ret', "Wealth ARR retention (blended)", lambda c: "=%s/%s" % (L('w_arr_rev', c), L('w_avg', c)), lambda c: "=%s/%s" % (L('w_arr_rev', c), L('w_avg', c)), P2),
    blank(),
    sec("C. WEALTH MANAGEMENT - TRANSACTION & BROKERAGE (TBR)"),
    row('tbr_aum', "TBR AUM (ex-custody), closing", [123437, 120343, 138720, 188888, 203875], lambda c: "=%s*(1+%s)" % (L('tbr_aum', prev(c)), X(A, 'as_tbr_g', c)), N0),
    row('tbr_avg', "TBR AUM, average", [124654, 120590, 130818, 158213, 209952], lambda c: "=AVERAGE(%s,%s)" % (L('tbr_aum', prev(c)), L('tbr_aum', c)), N0),
    row('tbr_ret', "TBR retention", lambda c: "=%s/%s" % (L('tbr_rev', c), L('tbr_avg', c)), lambda c: "=" + X(A, 'as_tbr_ret', c), P2),
    row('tbr_rev', "TBR revenue", [477, 400, 519, 744, 777], lambda c: "=%s*%s" % (L('tbr_avg', c), L('tbr_ret', c)), N0, bold=True,
        note="From Q4FY26 includes 360 ONE Capital (ex-B&K Securities), consolidated from FY26; guided run-rate Rs 175-200 Cr a quarter"),
    row('cust', "Custody AUM (memo, not modelled)", [65493, 66491, 127769, 145782, 158678], None, N0),
    blank(),
    sec("D. WEALTH MANAGEMENT - SEGMENT SUMMARY"),
    row('w_opr', "Wealth revenue from operations", sum_keys(RM, ['w_arr_rev', 'tbr_rev']), sum_keys(RM, ['w_arr_rev', 'tbr_rev']), N0, bold=True),
    row('w_oi', "Wealth other income (reported; not forecast by segment)", [112, 3, 107, 177, 61], None, N0),
    row('w_cost', "Wealth costs", [613, 527, 719, 950, 1240], lambda c: "=%s*%s" % (L('w_opr', c), X(A, 'as_w_cost', c)), N0),
    row('w_oppbt', "Wealth operating PBT", lambda c: "=%s-%s" % (L('w_opr', c), L('w_cost', c)), lambda c: "=%s-%s" % (L('w_opr', c), L('w_cost', c)), N0, bold=True),
    row('w_cti', "  Wealth cost / revenue from operations", lambda c: "=%s/%s" % (L('w_cost', c), L('w_opr', c)), lambda c: "=%s/%s" % (L('w_cost', c), L('w_opr', c)), P1),
    blank(),
    sec("E. ASSET MANAGEMENT (all AUM is ARR AUM; old basis excl. managed/syndicated assets)"),
    row('am_aum', "Asset Management ARR AUM, closing", [55574, 58298, 72248, 84395, 95206], lambda c: "=%s*(1+%s)" % (L('am_aum', prev(c)), X(A, 'as_am_g', c)), N0, bold=True),
    row('am_aif', "  Alternative Investment Funds", [32550, 34770, 38313, 41613, 52533], None, N0, ind=1),
    row('am_pms', "  Discretionary PMS", [18505, 18642, 24355, 31296, 30184], None, N0, ind=1),
    row('am_mf', "  Mutual Fund", [4519, 4886, 9580, 11486, 12489], None, N0, ind=1),
    row('am_flows', "AM ARR net flows (reported)", [11957, 5435, 421, 3640, 9299], None, N0),
    row('am_avg', "AM average ARR AUM", [49211, 56629, 65336, 81500, 93862], lambda c: "=AVERAGE(%s,%s)" % (L('am_aum', prev(c)), L('am_aum', c)), N0),
    row('am_ret', "AM ARR retention (incl. carry)", lambda c: "=%s/%s" % (L('am_rev', c), L('am_avg', c)), lambda c: "=" + X(A, 'as_am_ret', c), P2),
    row('am_rev', "AM ARR revenue", [360, 455, 483, 600, 781], lambda c: "=%s*%s" % (L('am_avg', c), L('am_ret', c)), N0, bold=True,
        note="Includes carry income (lumpy: Q1FY27 Rs 32 Cr, Q2FY27 Rs 34 Cr in AM; consolidated carry Rs 55 / 116 Cr)"),
    row('am_oi', "AM other income (reported; not forecast by segment)", [26, 1, 13, 29, 18], None, N0),
    row('am_cost', "AM costs", [171, 191, 238, 268, 328], lambda c: "=%s*%s" % (L('am_rev', c), X(A, 'as_am_cost', c)), N0),
    row('am_oppbt', "AM operating PBT", lambda c: "=%s-%s" % (L('am_rev', c), L('am_cost', c)), lambda c: "=%s-%s" % (L('am_rev', c), L('am_cost', c)), N0, bold=True),
    row('am_cti', "  AM cost / ARR revenue", lambda c: "=%s/%s" % (L('am_cost', c), L('am_rev', c)), lambda c: "=%s/%s" % (L('am_cost', c), L('am_rev', c)), P1),
    blank(),
    sec("F. CONSOLIDATED REVENUE AND COST BUILD"),
    row('c_arr', "Closing ARR AUM (Wealth + AM)", sum_keys(RM, ['w_arr', 'am_aum']), sum_keys(RM, ['w_arr', 'am_aum']), N0, bold=True),
    row('c_arr_g', "  YoY growth", lambda c: g(RM, 'c_arr', c), lambda c: g(RM, 'c_arr', c), P1),
    row('c_avg', "Average ARR AUM", sum_keys(RM, ['w_avg', 'am_avg']), sum_keys(RM, ['w_avg', 'am_avg']), N0),
    row('c_arr_rev', "ARR revenue", sum_keys(RM, ['w_arr_rev', 'am_rev']), sum_keys(RM, ['w_arr_rev', 'am_rev']), N0, bold=True),
    row('c_tbr', "Transaction & brokerage revenue", lambda c: "=" + L('tbr_rev', c), lambda c: "=" + L('tbr_rev', c), N0),
    row('c_opr', "Revenue from operations", sum_keys(RM, ['c_arr_rev', 'c_tbr']), sum_keys(RM, ['c_arr_rev', 'c_tbr']), N0, bold=True),
    row('c_oi', "Other income (treasury; incl. fair-value moves)", [137, 4, 119, 206, 79],
        lambda c: "=%s*%s" % (X(A, 'as_oi', c), X(BS, 'inv', prev(c))), N0,
        note="FY27E: H1FY27 actual only Rs 3 Cr (Q2 -44 on fair-value loss on NSE secondaries)"),
    row('c_tr', "Total revenue", sum_keys(RM, ['c_opr', 'c_oi']), sum_keys(RM, ['c_opr', 'c_oi']), N0, bold=True),
    row('c_ret', "Consolidated ARR retention", lambda c: "=%s/%s" % (L('c_arr_rev', c), L('c_avg', c)), lambda c: "=%s/%s" % (L('c_arr_rev', c), L('c_avg', c)), P2),
    row('c_cost', "Total costs (employee + admin)", sum_keys(RM, ['w_cost', 'am_cost']), sum_keys(RM, ['w_cost', 'am_cost']), N0, bold=True),
    row('c_emp', "  Employee costs", [602, 520, 709, 912, 1123], lambda c: "=%s*%s" % (L('c_cost', c), X(A, 'as_emp_share', c)), N0, ind=1),
    row('c_adm', "  Admin and other costs", lambda c: "=%s-%s" % (L('c_cost', c), L('c_emp', c)), lambda c: "=%s-%s" % (L('c_cost', c), L('c_emp', c)), N0, ind=1),
    row('c_oppbt', "Operating PBT", lambda c: "=%s-%s" % (L('c_opr', c), L('c_cost', c)), lambda c: "=%s-%s" % (L('c_opr', c), L('c_cost', c)), N0, bold=True),
    blank(),
    sec("G. AUM AND CLIENT KPIs (reported; AUM/KPIs not forecast beyond ARR/TBR)"),
    row('t_aum', "Total AUM (old basis, excl. managed/syndicated AM assets)", [327237, 340834, 466909, 581498, 674492], None, N0),
    row('w_aum', "Wealth Management AUM (incl. custody)", [271663, 282536, 394661, 497104, 579286], None, N0),
    row('w_exc', "Wealth AUM ex-custody", [206170, 216045, 266892, 351321, 420608], None, N0),
    row('cl', "No. of relevant client families", [6833, 6850, 7195, 7527, 8576], None, N0),
    row('cl10', "  Clients with AUM > Rs 10 Cr", [2222, 2314, 2750, 3324, 3777], None, N0, ind=1),
    row('rms', "No. of Relationship Managers", [164, 141, 152, 128, 163], None, N0),
    row('tls', "No. of Team Leaders", [64, 65, 94, 90, 92], None, N0),
    row('folios', "AM: No. of folios", [165063, 167832, 189366, 229360, 251836], None, N0),
    row('ips', "AM: No. of investment professionals", [46, 47, 62, 72, 81], None, N0),
]

# ---------------------------------------------------------------- Assumptions ----
def hist_from(f, start=1):
    return lambda c: None if AC.index(c) < start else f(c)

as_rows = [
    sec("MARKET INPUT"),
    row('cmp', "CMP (Rs) - ENTER current market price in cell B7 (valuation rows stay blank until entered)", None, None, N2, note="Single input; drives valuation rows on Ratios"),
    blank(),
    sec("1. WEALTH - ARR AUM GROWTH (closing, YoY)  [H1FY27A: Plus +17.9%, Distribution +14.2%, Lending +15.5% vs FY26 close]"),
    row('as_plus_g', "360 ONE Plus AUM growth", hist_from(lambda c: "=%s/%s-1" % (X(RM, 'plus', c), X(RM, 'plus', prev(c)))), [0.35, 0.25, 0.20, 0.18], P1),
    row('as_dist_g', "Distribution assets growth", hist_from(lambda c: "=%s/%s-1" % (X(RM, 'dist', c), X(RM, 'dist', prev(c)))), [0.17, 0.14, 0.13, 0.12], P1),
    row('as_lend_g', "Lending book growth", hist_from(lambda c: "=%s/%s-1" % (X(RM, 'lend', c), X(RM, 'lend', prev(c)))), [0.21, 0.16, 0.15, 0.14], P1),
    sub("2. WEALTH - ARR RETENTION (revenue / average AUM)  [H1FY27A: Plus 0.27%, Distribution 0.68%, Lending 5.1%]"),
    row('as_plus_ret', "360 ONE Plus", lambda c: "=" + X(RM, 'plus_ret', c) if c == 'F' else None, [0.0027, 0.0027, 0.0027, 0.0027], P2),
    row('as_dist_ret', "Distribution (guided 60-70 bps)", lambda c: "=" + X(RM, 'dist_ret', c) if c == 'F' else None, [0.0068, 0.0066, 0.0065, 0.0065], P2),
    row('as_lend_ret', "Lending book net yield", lambda c: "=" + X(RM, 'lend_ret', c) if c == 'F' else None, [0.0515, 0.0505, 0.0500, 0.0495], P2),
    sub("3. TBR AND ASSET MANAGEMENT"),
    row('as_tbr_g', "TBR AUM growth (closing)", hist_from(lambda c: "=%s/%s-1" % (X(RM, 'tbr_aum', c), X(RM, 'tbr_aum', prev(c)))), [0.20, 0.12, 0.12, 0.12], P1),
    row('as_tbr_ret', "TBR retention (guided Rs 175-200 Cr a quarter incl. B&K)", hist_from(lambda c: "=" + X(RM, 'tbr_ret', c), 0), [0.0036, 0.0036, 0.0036, 0.0036], P2),
    row('as_am_g', "AM ARR AUM growth (closing)", hist_from(lambda c: "=%s/%s-1" % (X(RM, 'am_aum', c), X(RM, 'am_aum', prev(c)))), [0.11, 0.11, 0.12, 0.12], P1),
    row('as_am_ret', "AM ARR retention (incl. carry)", hist_from(lambda c: "=" + X(RM, 'am_ret', c), 0), [0.0081, 0.0080, 0.0080, 0.0080], P2),
    sub("4. OTHER INCOME, COSTS, TAX"),
    row('as_oi', "Other income / opening investments", hist_from(lambda c: "=%s/%s" % (X(RM, 'c_oi', c), X(BS, 'inv', prev(c)))), [0.006, 0.010, 0.010, 0.010], P2),
    row('as_w_cost', "Wealth cost / wealth revenue from ops", hist_from(lambda c: "=" + X(RM, 'w_cti', c), 0), [0.545, 0.535, 0.530, 0.525], P1),
    row('as_am_cost', "AM cost / AM ARR revenue", hist_from(lambda c: "=" + X(RM, 'am_cti', c), 0), [0.45, 0.44, 0.435, 0.43], P1),
    row('as_emp_share', "Employee costs as % of total costs", hist_from(lambda c: "=%s/%s" % (X(RM, 'c_emp', c), X(RM, 'c_cost', c)), 0), [0.715, 0.715, 0.715, 0.715], P1),
    row('as_tax', "Effective tax rate", hist_from(lambda c: "=" + X(PL, 'tax_rate', c), 0), [0.23, 0.23, 0.23, 0.23], P1),
    row('as_esop', "Non-cash ESOP cost as % of employee costs", hist_from(lambda c: "=%s/%s" % (X(CF, 'esop', c), X(RM, 'c_emp', c)), 0), [0.11, 0.11, 0.11, 0.11], P1),
    sub("5. DIVIDEND AND EQUITY"),
    row('as_payout', "Dividend payout (% of PAT)", hist_from(lambda c: "=" + X(PL, 'payout', c), 0), [0.48, 0.42, 0.42, 0.42], P1,
        note="Declared so far for FY27: Rs 6.0 (Apr-26) + Rs 7.5 (Oct-26) = Rs 13.5 a share"),
    row('as_warrant', "Warrant balance proceeds (Rs Cr)", None, [1877.5, 0, 0, 0], N1,
        note="UBS 2.05 Cr warrants @ Rs 1,030 (75% due by 20-Jan-27) + Murarka 0.33 Cr @ Rs 1,174.76; 25% already received in FY26"),
    row('as_newsh', "New shares issued (Cr; warrants + ESOP)", None, [2.75, 0.25, 0.25, 0.25], N2),
    row('as_esopp', "ESOP exercise proceeds (Rs Cr)", None, [80, 60, 60, 60], N1),
    sub("6. BALANCE SHEET DRIVERS"),
    row('as_cash', "Cash & equivalents as % of opening total assets", hist_from(lambda c: "=%s/%s" % (X(BS, 'cash', c), X(BS, 'ta', prev(c)))), [0.025, 0.025, 0.025, 0.025], P1),
    row('as_bank', "Bank balance (other than cash) as % of opening total assets", hist_from(lambda c: "=%s/%s" % (X(BS, 'bank', c), X(BS, 'ta', prev(c)))), [0.04, 0.04, 0.04, 0.04], P1),
    row('as_tr', "Trade receivables as % of revenue from operations", hist_from(lambda c: "=%s/%s" % (X(BS, 'tr', c), X(RM, 'c_opr', c)), 0), [0.165, 0.165, 0.165, 0.165], P1),
    row('as_or', "Other receivables as % of revenue from operations", hist_from(lambda c: "=%s/%s" % (X(BS, 'orec', c), X(RM, 'c_opr', c)), 0), [0.12, 0.12, 0.12, 0.12], P1),
    row('as_loan', "Loans / wealth lending book", hist_from(lambda c: "=%s/%s" % (X(BS, 'loans', c), X(RM, 'lend', c)), 0), [0.92, 0.92, 0.92, 0.92], P1),
    row('as_inv_g', "Investments growth", hist_from(lambda c: "=%s/%s-1" % (X(BS, 'inv', c), X(BS, 'inv', prev(c)))), [0.14, 0.10, 0.10, 0.10], P1),
    row('as_ofa', "Other financial assets as % of revenue from ops", hist_from(lambda c: "=%s/%s" % (X(BS, 'ofa', c), X(RM, 'c_opr', c)), 0), [0.145, 0.145, 0.145, 0.145], P1),
    row('as_cta_g', "Current tax assets growth", hist_from(lambda c: "=%s/%s-1" % (X(BS, 'cta', c), X(BS, 'cta', prev(c)))), [0.10, 0.10, 0.10, 0.10], P1),
    row('as_onfa', "Other non-financial assets as % of revenue from ops", hist_from(lambda c: "=%s/%s" % (X(BS, 'onfa', c), X(RM, 'c_opr', c)), 0), [0.05, 0.05, 0.05, 0.05], P1),
    row('as_tp', "Trade payables as % of revenue from ops", hist_from(lambda c: "=%s/%s" % (X(BS, 'tp', c), X(RM, 'c_opr', c)), 0), [0.082, 0.082, 0.082, 0.082], P1),
    row('as_op', "Other payables as % of revenue from ops", hist_from(lambda c: "=%s/%s" % (X(BS, 'opay', c), X(RM, 'c_opr', c)), 0), [0.24, 0.24, 0.24, 0.24], P1),
    row('as_onfl', "Other non-financial liabilities as % of revenue from ops", hist_from(lambda c: "=%s/%s" % (X(BS, 'onfl', c), X(RM, 'c_opr', c)), 0), [0.026, 0.026, 0.026, 0.026], P1),
    row('as_capex', "Capex (PPE + intangibles) as % of revenue from ops", hist_from(lambda c: "=-%s/%s" % (X(CF, 'capex', c), X(RM, 'c_opr', c)), 0), [0.03, 0.03, 0.03, 0.03], P1),
    row('as_cx_ppe', "Share of capex into PPE (balance into intangibles)", None, [0.5, 0.5, 0.5, 0.5], P1),
    row('as_d_ppe', "Depreciation rate on opening PPE", None, [0.12, 0.12, 0.12, 0.12], P1),
    row('as_d_int', "Amortisation rate on opening other intangibles", None, [0.13, 0.13, 0.13, 0.13], P1),
    row('as_d_rou', "Depreciation rate on opening right-of-use assets", None, [0.15, 0.15, 0.15, 0.15], P1),
    row('as_lease', "Lease principal repaid as % of opening lease liability (= ROU additions)", None, [0.15, 0.15, 0.15, 0.15], P1),
    row('as_dsec', "Debt securities as % of (debt securities + other borrowings)", hist_from(lambda c: "=%s/(%s+%s)" % (X(BS, 'dsec', c), X(BS, 'dsec', c), X(BS, 'borr', c)), 0), [0.85, 0.85, 0.85, 0.85], P1),
]

# ---------------------------------------------------------------- P&L ----
def st(key, label, vals, **kw): return row(key, label, vals, None, kw.pop('fmt', N1), **kw)

pl_rows = [
    sec("A. MANAGEMENT P&L (company-reported format; revenue is net of finance cost, D&A and direct costs)"),
    row('arr_w', "ARR revenue - Wealth", lambda c: "=" + X(RM, 'w_arr_rev', c), lambda c: "=" + X(RM, 'w_arr_rev', c), N0, ind=1),
    row('arr_am', "ARR revenue - Asset Management", lambda c: "=" + X(RM, 'am_rev', c), lambda c: "=" + X(RM, 'am_rev', c), N0, ind=1),
    row('arr', "Annual recurring revenue", sum_keys(PL, ['arr_w', 'arr_am']), sum_keys(PL, ['arr_w', 'arr_am']), N0, bold=True),
    row('tbr', "Transaction & brokerage income", lambda c: "=" + X(RM, 'tbr_rev', c), lambda c: "=" + X(RM, 'tbr_rev', c), N0),
    row('opr', "Revenue from operations", sum_keys(PL, ['arr', 'tbr']), sum_keys(PL, ['arr', 'tbr']), N0, bold=True),
    row('oi', "Other income", lambda c: "=" + X(RM, 'c_oi', c), lambda c: "=" + X(RM, 'c_oi', c), N0),
    row('tr', "Total revenue", sum_keys(PL, ['opr', 'oi']), sum_keys(PL, ['opr', 'oi']), N0, bold=True),
    row('emp', "Employee costs", lambda c: "=" + X(RM, 'c_emp', c), lambda c: "=" + X(RM, 'c_emp', c), N0, ind=1),
    row('adm', "Admin and other costs", lambda c: "=" + X(RM, 'c_adm', c), lambda c: "=" + X(RM, 'c_adm', c), N0, ind=1),
    row('cost', "Total costs", sum_keys(PL, ['emp', 'adm']), sum_keys(PL, ['emp', 'adm']), N0, bold=True),
    row('oppbt', "Operating PBT (revenue from operations - costs)", lambda c: "=%s-%s" % (L('opr', c), L('cost', c)), lambda c: "=%s-%s" % (L('opr', c), L('cost', c)), N0, bold=True),
    row('pbt_pre', "Total revenue - costs", lambda c: "=%s-%s" % (L('tr', c), L('cost', c)), lambda c: "=%s-%s" % (L('tr', c), L('cost', c)), N0),
    row('bridge', "Exceptional items and rounding (statutory PBT - above)", lambda c: "=%s-%s" % (L('pbt', c), L('pbt_pre', c)), [0, 0, 0, 0], N1,
        note="FY25: Rs 87.6 Cr exceptional item. Forecast assumes none"),
    row('pbt', "Profit before tax", [751.30, 850.29, 1008.54, 1346.82, 1576.88], lambda c: "=%s+%s" % (L('pbt_pre', c), L('bridge', c)), N1, bold=True),
    row('tax', "Tax expense", [173.56, 192.40, 204.33, 331.52, 360.71], lambda c: "=%s*%s" % (L('pbt', c), X(A, 'as_tax', c)), N1),
    row('pat', "Profit after tax (statutory, excl. OCI)", lambda c: "=%s-%s" % (L('pbt', c), L('tax', c)), lambda c: "=%s-%s" % (L('pbt', c), L('tax', c)), N1, bold=True,
        note="Company's headline PAT (FY26 Rs 1,225 Cr) includes OCI and FCTR of Rs 9 Cr; this line excludes them"),
    row('tax_rate', "  Effective tax rate", lambda c: "=%s/%s" % (L('tax', c), L('pbt', c)), lambda c: "=%s/%s" % (L('tax', c), L('pbt', c)), P1),
    blank(),
    sec("B. PER SHARE AND DIVIDEND"),
    row('sh_close', "Closing shares (Cr; FV Re 1)", [35.48, "=" + "'Balance Sheet'!C%d" % 0, None, None, None], lambda c: "=" + X(BS, 'sc', c), N2,
        note="FY22 share capital Rs 17.74 Cr was at FV Rs 2 (pre bonus/split): shown x2 for a comparable Re 1 share count"),
    row('sh_avg', "Average shares (Cr)", lambda c: "=%s" % L('sh_close', c) if c == 'B' else "=AVERAGE(%s,%s)" % (L('sh_close', prev(c)), L('sh_close', c)),
        lambda c: "=AVERAGE(%s,%s)" % (L('sh_close', prev(c)), L('sh_close', c)), N2),
    row('eps', "EPS (Rs)", lambda c: "=%s/%s" % (L('pat', c), L('sh_avg', c)), lambda c: "=%s/%s" % (L('pat', c), L('sh_avg', c)), N2, bold=True),
    row('eps_rep', "EPS - basic as reported (memo)", [16.4, 18.5, 22.5, 27.1, 30.2], None, N1, note="Company 'Key Annual Highlights' slide"),
    row('dps', "DPS (Rs)", [13.8, 17.3, 16.5, 6.0, 12.0], lambda c: "=%s/%s" % (L('div', c), L('sh_avg', c)), N2),
    row('div', "Dividend (Rs Cr)", lambda c: "=%s*%s" % (L('dps', c), L('sh_avg', c)), lambda c: "=%s*%s" % (L('pat', c), X(A, 'as_payout', c)), N1),
    row('payout', "Payout ratio", lambda c: "=%s/%s" % (L('div', c), L('pat', c)), lambda c: "=%s/%s" % (L('div', c), L('pat', c)), P1),
    row('bvps', "Book value per share (Rs)", lambda c: "=%s/%s" % (X(BS, 'equity', c), L('sh_close', c)), lambda c: "=%s/%s" % (X(BS, 'equity', c), L('sh_close', c)), N1),
    blank(),
    sec("C. GROWTH (YoY)"),
    row('g_opr', "Revenue from operations", lambda c: g(PL, 'opr', c), lambda c: g(PL, 'opr', c), P1),
    row('g_arr', "ARR revenue", lambda c: g(PL, 'arr', c), lambda c: g(PL, 'arr', c), P1),
    row('g_tr', "Total revenue", lambda c: g(PL, 'tr', c), lambda c: g(PL, 'tr', c), P1),
    row('g_cost', "Total costs", lambda c: g(PL, 'cost', c), lambda c: g(PL, 'cost', c), P1),
    row('g_pbt', "PBT", lambda c: g(PL, 'pbt', c), lambda c: g(PL, 'pbt', c), P1),
    row('g_pat', "PAT", lambda c: g(PL, 'pat', c), lambda c: g(PL, 'pat', c), P1),
    row('g_eps', "EPS", lambda c: g(PL, 'eps', c), lambda c: g(PL, 'eps', c), P1),
    blank(),
    sec("D. STATUTORY CONSOLIDATED P&L (history only; forecast is built on the management P&L above)"),
    st('s_int', "Interest income", [505.05, 508.57, 766.36, 1063.89, 1290.91]),
    st('s_div', "Dividend & distribution income", [12.56, 2.01, 1.27, 0.11, 8.84]),
    st('s_fee', "Fees and commission income", [1091.85, 1203.76, 1277.72, 1805.21, 2102.99]),
    st('s_fv', "Net gain on fair value changes", [241.19, 188.29, 310.96, 501.50, 958.88]),
    st('s_prod', "Sale of products", [0, 0, 150.15, 0, 0]),
    row('s_rev', "Total revenue from operations", sum_keys(PL, ['s_int', 's_div', 's_fee', 's_fv', 's_prod']), None, N1, bold=True),
    st('s_oi', "Other income", [227.18, 158.91, 418.27, 313.79, 115.64]),
    row('s_ti', "Total income", sum_keys(PL, ['s_rev', 's_oi']), None, N1, bold=True),
    st('s_fin', "Finance costs", [369.85, 399.20, 643.49, 887.02, 1090.24]),
    st('s_fexp', "Fees and commission expenses", [178.84, 82.07, 114.48, 86.87, 87.14]),
    st('s_imp', "Impairment on financial instruments (incl. derecognition loss)", [-12.26, -0.45, 3.37, 11.04, 7.58]),
    st('s_stk', "Purchases of stock-in-trade", [0, 0, 150.04, 0, 0]),
    st('s_emp', "Employee benefits expenses", [590.33, 506.57, 686.69, 884.44, 1132.56]),
    st('s_da', "Depreciation and amortisation", [41.74, 46.31, 56.64, 70.53, 155.22]),
    st('s_oth', "Other expenses", [158.03, 177.55, 261.48, 310.15, 427.64]),
    row('s_exp', "Total expenses", sum_keys(PL, ['s_fin', 's_fexp', 's_imp', 's_stk', 's_emp', 's_da', 's_oth']), None, N1, bold=True),
    row('s_pbe', "Profit before exceptional items and tax", lambda c: "=%s-%s" % (L('s_ti', c), L('s_exp', c)), None, N1),
    st('s_exc', "Exceptional items", [0, 0, 0, 87.63, 0]),
    row('s_pbt', "Profit before tax", lambda c: "=%s-%s" % (L('s_pbe', c), L('s_exc', c)), None, N1, bold=True),
    row('s_chk', "  Check: statutory PBT - PBT above (should be 0)", lambda c: "=ROUND(%s-%s,1)" % (L('s_pbt', c), L('pbt', c)), None, N1),
    st('s_ct', "Current tax", [123.28, 226.02, 157.92, 311.98, 356.36]),
    st('s_dt', "Deferred tax", [50.28, -33.62, 46.41, 19.54, 4.35]),
    row('s_pat', "Profit for the year", lambda c: "=%s-%s-%s" % (L('s_pbt', c), L('s_ct', c), L('s_dt', c)), None, N1, bold=True),
    row('s_chk2', "  Check: profit - PAT above (should be 0)", lambda c: "=ROUND(%s-%s,1)" % (L('s_pat', c), L('pat', c)), None, N1),
]
# fix the sh_close hist placeholder (FY23..FY26 link to BS share capital)
for s in pl_rows:
    if s.get('key') == 'sh_close':
        s['hist'] = lambda c: 35.48 if c == 'B' else "=" + X(BS, 'sc', c)

# ---------------------------------------------------------------- Balance Sheet ----
def bsr(key, label, vals, fc, **kw): return row(key, label, vals, fc, kw.pop('fmt', N1), **kw)
def dl(key, c): return "(%s-%s)" % (L(key, c), L(key, prev(c)))

bs_rows = [
    sec("ASSETS"),
    bsr('cash', "Cash and cash equivalents", [488.57, 509.49, 442.74, 740.19, 569.24], lambda c: "=%s*%s" % (X(A, 'as_cash', c), L('ta', prev(c))), ind=1),
    bsr('bank', "Bank balance other than cash", [533.63, 216.07, 195.43, 351.39, 912.35], lambda c: "=%s*%s" % (X(A, 'as_bank', c), L('ta', prev(c))), ind=1),
    bsr('dera', "Derivative financial instruments", [0.13, 0.82, 0, 1.00, 0], lambda c: "=" + L('dera', prev(c)), ind=1),
    bsr('tr', "Trade receivables", [268.16, 302.84, 328.17, 443.06, 503.56], lambda c: "=%s*%s" % (X(A, 'as_tr', c), X(RM, 'c_opr', c)), ind=1),
    bsr('orec', "Other receivables", [245.02, 152.52, 94.99, 99.14, 314.09], lambda c: "=%s*%s" % (X(A, 'as_or', c), X(RM, 'c_opr', c)), ind=1),
    bsr('loans', "Loans", [3916.95, 4910.08, 6368.67, 8411.03, 11126.34], lambda c: "=%s*%s" % (X(A, 'as_loan', c), X(RM, 'lend', c)), ind=1),
    bsr('inv', "Investments", [4072.39, 3609.17, 5947.67, 7608.12, 8842.44], lambda c: "=%s*(1+%s)" % (L('inv', prev(c)), X(A, 'as_inv_g', c)), ind=1),
    bsr('ofa', "Other financial assets", [188.46, 285.51, 371.71, 329.88, 445.73], lambda c: "=%s*%s" % (X(A, 'as_ofa', c), X(RM, 'c_opr', c)), ind=1),
    row('fa', "Total financial assets", sum_keys(BS, ['cash', 'bank', 'dera', 'tr', 'orec', 'loans', 'inv', 'ofa']), sum_keys(BS, ['cash', 'bank', 'dera', 'tr', 'orec', 'loans', 'inv', 'ofa']), N1, bold=True),
    bsr('cta', "Current tax assets (net)", [131.80, 155.75, 216.79, 273.50, 364.52], lambda c: "=%s*(1+%s)" % (L('cta', prev(c)), X(A, 'as_cta_g', c)), ind=1),
    bsr('dta', "Deferred tax assets (net)", [9.87, 1.35, 4.49, 0.47, 1.98], lambda c: "=" + L('dta', prev(c)), ind=1),
    bsr('ppe', "Property, plant and equipment", [277.78, 285.01, 300.15, 290.18, 363.06],
        lambda c: "=%s*(1-%s)+%s*%s" % (L('ppe', prev(c)), X(A, 'as_d_ppe', c), X(A, 'as_cx_ppe', c), "-" + X(CF, 'capex', c)), ind=1),
    bsr('cwip', "Capital WIP and intangibles under development", [0.27, 39.16, 63.86, 88.22, 0], lambda c: "=0", ind=1),
    bsr('gw', "Goodwill", [373.39, 417.55, 417.55, 667.93, 2498.09], lambda c: "=" + L('gw', prev(c)), ind=1),
    bsr('oint', "Other intangible assets", [149.91, 144.17, 165.56, 263.41, 615.42],
        lambda c: "=%s*(1-%s)+(1-%s)*%s+%s" % (L('oint', prev(c)), X(A, 'as_d_int', c), X(A, 'as_cx_ppe', c), "-" + X(CF, 'capex', c), L('cwip', prev(c))), ind=1),
    bsr('rou', "Right-of-use assets", [14.91, 33.02, 56.47, 59.83, 492.88],
        lambda c: "=%s*(1-%s)+%s*%s" % (L('rou', prev(c)), X(A, 'as_d_rou', c), X(A, 'as_lease', c), L('lease', prev(c))), ind=1),
    bsr('onfa', "Other non-financial assets", [72.88, 129.55, 144.60, 141.35, 151.65], lambda c: "=%s*%s" % (X(A, 'as_onfa', c), X(RM, 'c_opr', c)), ind=1),
    row('nfa', "Total non-financial assets", sum_keys(BS, ['cta', 'dta', 'ppe', 'cwip', 'gw', 'oint', 'rou', 'onfa']), sum_keys(BS, ['cta', 'dta', 'ppe', 'cwip', 'gw', 'oint', 'rou', 'onfa']), N1, bold=True),
    row('ta', "TOTAL ASSETS", sum_keys(BS, ['fa', 'nfa']), sum_keys(BS, ['fa', 'nfa']), N1, bold=True),
    blank(),
    sec("LIABILITIES AND EQUITY"),
    bsr('derl', "Derivative financial instruments", [140.57, 95.67, 185.26, 148.13, 47.69], lambda c: "=" + L('derl', prev(c)), ind=1),
    bsr('tp', "Trade payables", [176.26, 135.57, 160.63, 202.63, 250.63], lambda c: "=%s*%s" % (X(A, 'as_tp', c), X(RM, 'c_opr', c)), ind=1),
    bsr('opay', "Other payables", [497.56, 389.29, 408.80, 412.51, 753.16], lambda c: "=%s*%s" % (X(A, 'as_op', c), X(RM, 'c_opr', c)), ind=1),
    bsr('lease', "Lease liabilities", [17.41, 36.38, 60.87, 65.46, 479.36], lambda c: "=%s-%s*%s+%s*%s" % (L('lease', prev(c)), X(A, 'as_lease', c), L('lease', prev(c)), X(A, 'as_lease', c), L('lease', prev(c))), ind=1,
        note="Forecast holds lease liability flat (ROU additions assumed = principal repaid)"),
    bsr('dsec', "Debt securities", [5453.33, 6543.46, 6833.95, 7909.78, 12962.37],
        lambda c: "=%s*%s" % (X(A, 'as_dsec', c), L('debt_plug', c)), ind=1),
    bsr('borr', "Borrowings (other than debt securities)", [100.06, 201.40, 2456.34, 3050.29, 2357.90], lambda c: "=%s-%s" % (L('debt_plug', c), L('dsec', c)), ind=1),
    bsr('subl', "Subordinated liabilities", [254.19, 2.43, 120.77, 134.67, 131.68], lambda c: "=" + L('subl', prev(c)), ind=1),
    bsr('ofl', "Other financial liabilities", [922.90, 549.00, 1283.14, 531.74, 24.01], lambda c: "=" + L('ofl', prev(c)), ind=1),
    row('fl', "Total financial liabilities", sum_keys(BS, ['derl', 'tp', 'opay', 'lease', 'dsec', 'borr', 'subl', 'ofl']), sum_keys(BS, ['derl', 'tp', 'opay', 'lease', 'dsec', 'borr', 'subl', 'ofl']), N1, bold=True),
    bsr('ctl', "Current tax liabilities (net)", [35.67, 51.38, 6.28, 67.67, 55.19], lambda c: "=" + L('ctl', prev(c)), ind=1),
    bsr('prov', "Provisions", [7.41, 10.25, 17.26, 27.57, 25.22], lambda c: "=" + L('prov', prev(c)), ind=1),
    bsr('dtl', "Deferred tax liabilities (net)", [67.15, 24.60, 73.28, 87.91, 197.46], lambda c: "=" + L('dtl', prev(c)), ind=1),
    bsr('onfl', "Other non-financial liabilities", [48.08, 26.19, 62.54, 65.22, 81.13], lambda c: "=%s*%s" % (X(A, 'as_onfl', c), X(RM, 'c_opr', c)), ind=1),
    row('nfl', "Total non-financial liabilities", sum_keys(BS, ['ctl', 'prov', 'dtl', 'onfl']), sum_keys(BS, ['ctl', 'prov', 'dtl', 'onfl']), N1, bold=True),
    bsr('sc', "Equity share capital (FV Re 1 from FY23)", [17.74, 35.61, 35.89, 39.31, 40.61], lambda c: "=%s+%s" % (L('sc', prev(c)), X(A, 'as_newsh', c)), ind=1),
    bsr('oe', "Other equity", [3005.79, 3086.34, 3413.84, 7025.81, 9794.94],
        lambda c: "=%s+%s-%s+%s+%s+%s-%s" % (L('oe', prev(c)), X(PL, 'pat', c), X(PL, 'div', c), "(%s*%s)" % (X(A, 'as_esop', c), X(RM, 'c_emp', c)), X(A, 'as_warrant', c), X(A, 'as_esopp', c), X(A, 'as_newsh', c)), ind=1,
        note="Forecast = opening + PAT - dividend + ESOP reserve + warrant/ESOP proceeds - face value of new shares (booked in capital)"),
    bsr('nci', "Non-controlling interest", [0, 4.49, 0, 0, 0], lambda c: "=" + L('nci', prev(c)), ind=1),
    row('equity', "Total equity", sum_keys(BS, ['sc', 'oe', 'nci']), sum_keys(BS, ['sc', 'oe', 'nci']), N1, bold=True),
    row('tle', "TOTAL LIABILITIES AND EQUITY", sum_keys(BS, ['fl', 'nfl', 'equity']), sum_keys(BS, ['fl', 'nfl', 'equity']), N1, bold=True),
    row('chk', "  Check: assets - liabilities and equity (should be 0)", lambda c: "=ROUND(%s-%s,2)" % (L('ta', c), L('tle', c)), lambda c: "=ROUND(%s-%s,2)" % (L('ta', c), L('tle', c)), N2),
    blank(),
    sec("MEMO"),
    row('debt_plug', "Total debt securities + other borrowings (forecast plug)", lambda c: "=%s+%s" % (L('dsec', c)), None, N1),
    row('tb', "Total borrowings (debt securities + other + subordinated)", lambda c: "=%s+%s+%s" % (L('dsec', c), L('borr', c), L('subl', c)), lambda c: "=%s+%s+%s" % (L('dsec', c), L('borr', c), L('subl', c)), N1, bold=True),
    row('nd', "Net debt (borrowings - cash - bank balance)", lambda c: "=%s-%s-%s" % (L('tb', c), L('cash', c), L('bank', c)), lambda c: "=%s-%s-%s" % (L('tb', c), L('cash', c), L('bank', c)), N1),
    row('tnw', "Tangible net worth (equity - goodwill - intangibles)", lambda c: "=%s-%s-%s-%s" % (L('equity', c), L('gw', c), L('oint', c), L('cwip', c)), lambda c: "=%s-%s-%s-%s" % (L('equity', c), L('gw', c), L('oint', c), L('cwip', c)), N1, bold=True),
]
# debt_plug: history = debt securities + other borrowings; forecast = total assets less all other liabilities and equity
for s in bs_rows:
    if s.get('key') == 'debt_plug':
        s['hist'] = lambda c: "=%s+%s" % (L('dsec', c), L('borr', c))
        s['fc'] = lambda c: "=%s-(%s+%s+%s+%s+%s+%s+%s+%s+%s+%s+%s)" % (
            L('ta', c), L('derl', c), L('tp', c), L('opay', c), L('lease', c), L('subl', c), L('ofl', c),
            L('ctl', c), L('prov', c), L('dtl', c), L('onfl', c), L('equity', c))

# ---------------------------------------------------------------- Cash Flow ----
def d_(key, c, sign=1):
    return ("(%s-%s)" % (X(BS, key, c), X(BS, key, prev(c))))

cf_rows = [
    sec("A. OPERATING ACTIVITIES"),
    row('pbt', "Profit before tax (after exceptional items)", [751.30, 850.29, 1008.54, 1346.82, 1576.88], lambda c: "=" + X(PL, 'pbt', c), N1),
    row('da', "Depreciation and amortisation", [41.74, 46.31, 56.64, 70.53, 155.22],
        lambda c: "=%s*%s+%s*%s+%s*%s" % (X(A, 'as_d_ppe', c), X(BS, 'ppe', prev(c)), X(A, 'as_d_int', c), X(BS, 'oint', prev(c)), X(A, 'as_d_rou', c), X(BS, 'rou', prev(c))), N1),
    row('esop', "Non-cash employee share-based payments", [30.38, 24.95, 49.89, 101.63, 133.87], lambda c: "=%s*%s" % (X(A, 'as_esop', c), X(RM, 'c_emp', c)), N1),
    row('fvchg', "Net change in fair value of investments (non-cash)", [-477.65, -267.18, -739.12, -936.17, -992.61], [0, 0, 0, 0], N1),
    row('oth_adj', "Other non-cash and interest adjustments (balancing line to reported total)",
        [-(751.30 + 41.74 + 30.38 - 477.65) + 596.93, -(850.29 + 46.31 + 24.95 - 267.18) + 285.18, -(1008.54 + 56.64 + 49.89 - 739.12) + 556.23, -(1346.82 + 70.53 + 101.63 - 936.17) + 600.98, -(1576.88 + 155.22 + 133.87 - 992.61) + 825.80], [0, 0, 0, 0], N1),
    row('opbwc', "Operating profit before working-capital changes", sum_keys(CF, ['pbt', 'da', 'esop', 'fvchg', 'oth_adj']), sum_keys(CF, ['pbt', 'da', 'esop', 'fvchg', 'oth_adj']), N1, bold=True),
    row('wc', "Working-capital changes (assets and liabilities)", [776.35, -389.58, 670.38, -195.31 - 600.98, 216.65 - 825.80],
        lambda c: "=-%s-%s-%s-%s-%s+%s+%s+%s+%s+%s+%s+%s-%s" % (
            d_('tr', c), d_('orec', c), d_('ofa', c), d_('onfa', c), d_('dta', c),
            d_('tp', c), d_('opay', c), d_('onfl', c), d_('ofl', c), d_('prov', c), d_('dtl', c), d_('derl', c), d_('dera', c)), N1),
    row('loans', "Increase in loans (net disbursed)", [-240.99, -983.86, -1432.59, -1961.33, -2646.94], lambda c: "=-" + d_('loans', c), N1),
    row('taxp', "Net income tax paid", [-203.49, -234.25, -264.13, -305.53, -490.76],
        lambda c: "=-%s-%s+%s" % (X(PL, 'tax', c), d_('cta', c), d_('ctl', c)), N1),
    row('cfo', "NET CASH FROM OPERATING ACTIVITIES", sum_keys(CF, ['opbwc', 'wc', 'loans', 'taxp']), sum_keys(CF, ['opbwc', 'wc', 'loans', 'taxp']), N1, bold=True),
    blank(),
    sec("B. INVESTING ACTIVITIES"),
    row('invs', "Net (purchase) / sale of investments", [-1090.08, 809.75, -1476.85, -738.94, -227.37], lambda c: "=-" + d_('inv', c), N1),
    row('acq', "Acquisition of subsidiaries / businesses (net of cash)", [0, -36.78, -4.51, -82.11, -1032.70], lambda c: "=-" + d_('gw', c), N1),
    row('fd', "Bank deposits (placed) / matured", [-32.33, 55.23, -12.68, -152.75, -325.05], lambda c: "=-" + d_('bank', c), N1),
    row('capex', "Capex (PPE and intangibles, net of sales)", [-16.38, -72.98, -101.07, -47.10, -95.51], lambda c: "=-%s*%s" % (X(A, 'as_capex', c), X(RM, 'c_opr', c)), N1),
    row('intdiv', "Interest and dividend received (investing)", [10.68, 21.41, 20.53, 28.93, 67.36], [0, 0, 0, 0], N1),
    row('cfi', "NET CASH FROM INVESTING ACTIVITIES", sum_keys(CF, ['invs', 'acq', 'fd', 'capex', 'intdiv']), sum_keys(CF, ['invs', 'acq', 'fd', 'capex', 'intdiv']), N1, bold=True),
    blank(),
    sec("C. FINANCING ACTIVITIES"),
    row('shiss', "Proceeds from share issue (net of expenses)", [43.47, 18.74, 66.11, 2435.06, 89.95], lambda c: "=%s+%s-%s*0" % (X(A, 'as_esopp', c), "0", "0"), N1),
    row('warr', "Money received against share warrants / conversion", [0, 0, 0, 0, 625.84], lambda c: "=" + X(A, 'as_warrant', c), N1),
    row('divp', "Dividends paid", [-485.78, -613.13, -590.04, -216.69, -479.20], lambda c: "=-" + X(PL, 'div', c), N1),
    row('borrn', "Net proceeds from borrowings", [736.36, 1227.85, 2563.77, 1665.58, 4373.24],
        lambda c: "=%s-%s" % (X(BS, 'tb', c), X(BS, 'tb', prev(c))), N1),
    row('leasep', "Lease principal and interest paid", [-42.82, -77.91, -62.10, -134.80, -252.83], lambda c: "=-%s*%s" % (X(A, 'as_lease', c), X(BS, 'lease', prev(c))), N1),
    row('cff', "NET CASH FROM FINANCING ACTIVITIES", sum_keys(CF, ['shiss', 'warr', 'divp', 'borrn', 'leasep']), sum_keys(CF, ['shiss', 'warr', 'divp', 'borrn', 'leasep']), N1, bold=True),
    blank(),
    row('fx', "Effect of exchange-rate changes on cash", [0, 11.25, 0.20, 2.44, 6.38], [0, 0, 0, 0], N1),
    row('net', "NET CHANGE IN CASH AND CASH EQUIVALENTS", sum_keys(CF, ['cfo', 'cfi', 'cff', 'fx']), sum_keys(CF, ['cfo', 'cfi', 'cff', 'fx']), N1, bold=True),
    row('open', "Opening cash and cash equivalents", [436.65, 488.57, 509.49, 442.74, 740.19], lambda c: "=" + L('close', prev(c)), N1),
    row('close', "Closing cash and cash equivalents", lambda c: "=%s+%s" % (L('open', c), L('net', c)), lambda c: "=%s+%s" % (L('open', c), L('net', c)), N1, bold=True),
    row('chk', "  Check: closing cash - balance-sheet cash (should be 0)", lambda c: "=ROUND(%s-%s,1)" % (L('close', c), X(BS, 'cash', c)), lambda c: "=ROUND(%s-%s,1)" % (L('close', c), X(BS, 'cash', c)), N1),
    blank(),
    text("History: reported totals (CFO / CFI / CFF) are pinned; 'other adjustments' and 'working-capital changes' absorb sub-line differences between annual reports. FY22 from AR2023, FY23 from AR2024, FY24 from AR2025, FY25-26 from AR2026 (latest restated)."),
    text("Forecast: indirect method built from balance-sheet movements; borrowings are the balance-sheet plug, so net borrowings = change in total borrowings."),
]
# the share-issue forecast formula above is simplified to ESOP proceeds only
for s in cf_rows:
    if s.get('key') == 'shiss':
        s['fc'] = lambda c: "=" + X(A, 'as_esopp', c)

# ---------------------------------------------------------------- Ratios ----
def avg2(sheet, key, c): return "AVERAGE(%s,%s)" % (X(sheet, key, prev(c)), X(sheet, key, c))
def from_c(f): return lambda c: None if c == 'B' else f(c)

rt_rows = [
    sec("A. GROWTH"),
    row('g_arr_aum', "Closing ARR AUM growth", lambda c: g(RM, 'c_arr', c) and "=IFERROR(%s/%s-1,\"\")" % (X(RM, 'c_arr', c), X(RM, 'c_arr', prev(c))) if prev(c) else None,
        lambda c: "=IFERROR(%s/%s-1,\"\")" % (X(RM, 'c_arr', c), X(RM, 'c_arr', prev(c))), P1),
    row('g_rev', "Revenue from operations growth", from_c(lambda c: "=" + X(PL, 'g_opr', c)), lambda c: "=" + X(PL, 'g_opr', c), P1),
    row('g_pat', "PAT growth", from_c(lambda c: "=" + X(PL, 'g_pat', c)), lambda c: "=" + X(PL, 'g_pat', c), P1),
    row('g_eps', "EPS growth", from_c(lambda c: "=" + X(PL, 'g_eps', c)), lambda c: "=" + X(PL, 'g_eps', c), P1),
    blank(),
    sec("B. REVENUE QUALITY AND YIELD"),
    row('arr_share', "ARR as % of revenue from operations", lambda c: "=%s/%s" % (X(PL, 'arr', c), X(PL, 'opr', c)), lambda c: "=%s/%s" % (X(PL, 'arr', c), X(PL, 'opr', c)), P1),
    row('tbr_share', "TBR as % of revenue from operations", lambda c: "=%s/%s" % (X(PL, 'tbr', c), X(PL, 'opr', c)), lambda c: "=%s/%s" % (X(PL, 'tbr', c), X(PL, 'opr', c)), P1),
    row('ret', "Blended ARR retention (on average ARR AUM)", lambda c: "=" + X(RM, 'c_ret', c), lambda c: "=" + X(RM, 'c_ret', c), P2),
    row('yld', "Revenue from operations / average ARR AUM", lambda c: "=%s/%s" % (X(PL, 'opr', c), X(RM, 'c_avg', c)), lambda c: "=%s/%s" % (X(PL, 'opr', c), X(RM, 'c_avg', c)), P2),
    blank(),
    sec("C. COST AND MARGINS"),
    row('cti_op', "Cost / revenue from operations", lambda c: "=%s/%s" % (X(PL, 'cost', c), X(PL, 'opr', c)), lambda c: "=%s/%s" % (X(PL, 'cost', c), X(PL, 'opr', c)), P1),
    row('cti_tot', "Cost / total revenue (company 'cost to income')", lambda c: "=%s/%s" % (X(PL, 'cost', c), X(PL, 'tr', c)), lambda c: "=%s/%s" % (X(PL, 'cost', c), X(PL, 'tr', c)), P1),
    row('emp_pct', "Employee cost / total costs", lambda c: "=%s/%s" % (X(PL, 'emp', c), X(PL, 'cost', c)), lambda c: "=%s/%s" % (X(PL, 'emp', c), X(PL, 'cost', c)), P1),
    row('opm', "Operating PBT margin (on revenue from operations)", lambda c: "=%s/%s" % (X(PL, 'oppbt', c), X(PL, 'opr', c)), lambda c: "=%s/%s" % (X(PL, 'oppbt', c), X(PL, 'opr', c)), P1),
    row('patm', "PAT margin (on total revenue)", lambda c: "=%s/%s" % (X(PL, 'pat', c), X(PL, 'tr', c)), lambda c: "=%s/%s" % (X(PL, 'pat', c), X(PL, 'tr', c)), P1),
    row('w_oppm', "Wealth operating PBT margin", lambda c: "=%s/%s" % (X(RM, 'w_oppbt', c), X(RM, 'w_opr', c)), lambda c: "=%s/%s" % (X(RM, 'w_oppbt', c), X(RM, 'w_opr', c)), P1),
    row('am_oppm', "Asset Management operating PBT margin", lambda c: "=%s/%s" % (X(RM, 'am_oppbt', c), X(RM, 'am_rev', c)), lambda c: "=%s/%s" % (X(RM, 'am_oppbt', c), X(RM, 'am_rev', c)), P1),
    blank(),
    sec("D. RETURNS"),
    row('roe', "Return on average equity", from_c(lambda c: "=%s/%s" % (X(PL, 'pat', c), avg2(BS, 'equity', c))), lambda c: "=%s/%s" % (X(PL, 'pat', c), avg2(BS, 'equity', c)), P1,
        note="Company reports RoE on the same basis (FY26 13.6%; FY27 dips because the Rs 1.9k Cr warrant money lands before it is deployed)"),
    row('rote', "Return on average tangible net worth", from_c(lambda c: "=%s/%s" % (X(PL, 'pat', c), avg2(BS, 'tnw', c))), lambda c: "=%s/%s" % (X(PL, 'pat', c), avg2(BS, 'tnw', c)), P1,
        note="Company reports tangible RoE of 19.3% for FY26 (management target: back toward ~25%)"),
    row('roa', "Return on average assets", from_c(lambda c: "=%s/%s" % (X(PL, 'pat', c), avg2(BS, 'ta', c))), lambda c: "=%s/%s" % (X(PL, 'pat', c), avg2(BS, 'ta', c)), P2),
    row('rep_roe', "RoE as reported by company (memo)", [0.202, 0.220, 0.244, 0.207, 0.136], None, P1),
    row('rep_rote', "Tangible RoE as reported by company (memo)", [0.247, 0.267, 0.301, 0.243, 0.193], None, P1),
    blank(),
    sec("E. BALANCE SHEET AND LEVERAGE"),
    row('de', "Total borrowings / equity (x)", lambda c: "=%s/%s" % (X(BS, 'tb', c), X(BS, 'equity', c)), lambda c: "=%s/%s" % (X(BS, 'tb', c), X(BS, 'equity', c)), X2),
    row('nde', "Net debt / equity (x)", lambda c: "=%s/%s" % (X(BS, 'nd', c), X(BS, 'equity', c)), lambda c: "=%s/%s" % (X(BS, 'nd', c), X(BS, 'equity', c)), X2),
    row('lev', "Total assets / equity (x)", lambda c: "=%s/%s" % (X(BS, 'ta', c), X(BS, 'equity', c)), lambda c: "=%s/%s" % (X(BS, 'ta', c), X(BS, 'equity', c)), X2),
    row('debt_cov', "Borrowings / (loans + investments)", lambda c: "=%s/(%s+%s)" % (X(BS, 'tb', c), X(BS, 'loans', c), X(BS, 'inv', c)), lambda c: "=%s/(%s+%s)" % (X(BS, 'tb', c), X(BS, 'loans', c), X(BS, 'inv', c)), P1),
    row('gw_eq', "Goodwill + intangibles / equity", lambda c: "=(%s+%s+%s)/%s" % (X(BS, 'gw', c), X(BS, 'oint', c), X(BS, 'cwip', c), X(BS, 'equity', c)), lambda c: "=(%s+%s+%s)/%s" % (X(BS, 'gw', c), X(BS, 'oint', c), X(BS, 'cwip', c), X(BS, 'equity', c)), P1),
    blank(),
    sec("F. PRODUCTIVITY (Wealth)"),
    row('aum_rm', "Wealth ARR AUM per RM (Rs Cr)", lambda c: "=%s/%s" % (X(RM, 'w_arr', c), X(RM, 'rms', c)), None, N0),
    row('rev_rm', "Wealth revenue from operations per RM (Rs Cr)", lambda c: "=%s/%s" % (X(RM, 'w_opr', c), X(RM, 'rms', c)), None, N1),
    row('aum_cl', "Wealth AUM ex-custody per client family (Rs Cr)", lambda c: "=%s/%s" % (X(RM, 'w_exc', c), X(RM, 'cl', c)), None, N1),
    row('cl10_pct', "Clients > Rs 10 Cr as % of client families", lambda c: "=%s/%s" % (X(RM, 'cl10', c), X(RM, 'cl', c)), None, P1),
    blank(),
    sec("G. PER SHARE AND VALUATION (at CMP in Assumptions)"),
    row('eps', "EPS (Rs)", lambda c: "=" + X(PL, 'eps', c), lambda c: "=" + X(PL, 'eps', c), N2),
    row('bvps', "Book value per share (Rs)", lambda c: "=" + X(PL, 'bvps', c), lambda c: "=" + X(PL, 'bvps', c), N1),
    row('tbvps', "Tangible book value per share (Rs)", lambda c: "=%s/%s" % (X(BS, 'tnw', c), X(PL, 'sh_close', c)), lambda c: "=%s/%s" % (X(BS, 'tnw', c), X(PL, 'sh_close', c)), N1),
    row('dps', "DPS (Rs)", lambda c: "=" + X(PL, 'dps', c), lambda c: "=" + X(PL, 'dps', c), N2),
    row('payout', "Payout ratio", lambda c: "=" + X(PL, 'payout', c), lambda c: "=" + X(PL, 'payout', c), P1),
    row('pe', "P/E (x) on year's EPS", lambda c: "=IF(%s=0,\"\",%s/%s)" % (X(A, 'cmp', 'B'), X(A, 'cmp', 'B'), L('eps', c)), lambda c: "=IF(%s=0,\"\",%s/%s)" % (X(A, 'cmp', 'B'), X(A, 'cmp', 'B'), L('eps', c)), X2),
    row('pb', "P/BV (x)", lambda c: "=IF(%s=0,\"\",%s/%s)" % (X(A, 'cmp', 'B'), X(A, 'cmp', 'B'), L('bvps', c)), lambda c: "=IF(%s=0,\"\",%s/%s)" % (X(A, 'cmp', 'B'), X(A, 'cmp', 'B'), L('bvps', c)), X2),
    row('ptb', "P/TBV (x)", lambda c: "=IF(%s=0,\"\",%s/%s)" % (X(A, 'cmp', 'B'), X(A, 'cmp', 'B'), L('tbvps', c)), lambda c: "=IF(%s=0,\"\",%s/%s)" % (X(A, 'cmp', 'B'), X(A, 'cmp', 'B'), L('tbvps', c)), X2),
    row('dy', "Dividend yield", lambda c: "=IF(%s=0,\"\",%s/%s)" % (X(A, 'cmp', 'B'), L('dps', c), X(A, 'cmp', 'B')), lambda c: "=IF(%s=0,\"\",%s/%s)" % (X(A, 'cmp', 'B'), L('dps', c), X(A, 'cmp', 'B')), P1),
    row('mcap', "Market cap at CMP on closing shares (Rs Cr)", lambda c: "=%s*%s" % (X(A, 'cmp', 'B'), X(PL, 'sh_close', c)), lambda c: "=%s*%s" % (X(A, 'cmp', 'B'), X(PL, 'sh_close', c)), N0),
    row('mcap_aum', "Market cap / closing ARR AUM", lambda c: "=%s/%s" % (L('mcap', c), X(RM, 'c_arr', c)), lambda c: "=%s/%s" % (L('mcap', c), X(RM, 'c_arr', c)), P2),
]
# tidy the first ratio row (growth of ARR AUM) to a plain formula
for s in rt_rows:
    if s.get('key') == 'g_arr_aum':
        s['hist'] = lambda c: None if c == 'B' else "=IFERROR(%s/%s-1,\"\")" % (X(RM, 'c_arr', c), X(RM, 'c_arr', prev(c)))

define(A, "Assumptions: historical columns show the implied actual (formula); forecast columns are inputs (blue). Change here, everything flows.", as_rows)
define(RM, "Revenue Model: AUM x retention build for Wealth (ARR + TBR) and Asset Management, plus the cost build", rm_rows)
define(PL, "Profit & Loss: management format (primary) with statutory P&L for history", pl_rows)
define(BS, "Balance Sheet (statutory consolidated): borrowings are the plug; equity rolls from PAT, dividend, ESOP and the UBS warrant money", bs_rows)
define(CF, "Cash Flow (statutory consolidated, indirect)", cf_rows)
define(RT, "Ratios and valuation", rt_rows)

if __name__ == "__main__" or True:
    exec(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "build_360one_part2.py"), encoding="utf-8").read())
