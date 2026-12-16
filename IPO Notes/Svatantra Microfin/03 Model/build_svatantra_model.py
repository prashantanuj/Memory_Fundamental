"""Svatantra Microfin model (house 9-tab NBFC pattern + IPO Valuation). Rerun regenerates the file.
Source of actuals: RHP dated 10-Dec-2026 (see ..\\02 Data Collection). Rs crore; Ratios tab in Rs million.
_engine.py holds the sheet helpers shared with the earlier IPO models."""
from _engine import *

# =====================================================================================
es = S('Executive Summary', 'SVATANTRA MICROFIN LTD - IPO FINANCIAL MODEL - EXECUTIVE SUMMARY', (62, 14, 14, 14, 14, 14, 14))
rt = S('Ratios', 'SVATANTRA MICROFIN - RATIO ANALYSIS')
sp = S('Segment Profile', 'YIELD, FUNDING AND COST DRIVERS')
pl = S('PL', 'PROFIT AND LOSS (Rs crore)')
bs = S('BS', 'BALANCE SHEET (Rs crore)')
da = S('Disbursement-AUM', 'DISBURSEMENT-LED AUM BUILD (Rs crore)')
hy = S('Half-Yearly', 'HALF-YEARLY VIEW (Rs crore) - the RHP gives half-years, not quarters')
aq = S('Asset Quality', 'ASSET QUALITY (Rs crore)')
ca = S('Capital Adequacy', 'CAPITAL ADEQUACY (Rs crore) - Svatantra Microfin standalone')
iv = S('IPO Valuation', 'IPO TERMS AND VALUATION')

SEG = [('m', 'Microfinance'), ('h', 'Housing finance and LAP (subsidiary)')]

# ------------------------------------------------------------------ Disbursement-AUM
da.head('Rs crore')
da.sec('1. Disbursements (FY27E-29E: growth input)')
dis_h = {'m': [8965.7, 12622.6, 19387.7], 'h': [764.2, 569.1, 854.3]}
dis_g = {'m': [0.22, 0.20, 0.20], 'h': [0.52, 0.30, 0.25]}
for k, n in SEG:
    da.row('g_' + k, f'{n} - disbursement growth', [None, f'[d_{k}]/[d_{k}~]-1', f'[d_{k}]/[d_{k}~]-1'], dis_g[k], PCT)
    da.row('d_' + k, f'{n} - disbursements', dis_h[k], f'[d_{k}~]*(1+[g_{k}])')
da.row('dis', 'Total disbursements', '[d_m]+[d_h]', '[d_m]+[d_h]', bold=True)
da.row(None, 'Total disbursement growth', [0.3997, '[dis]/[dis~]-1', '[dis]/[dis~]-1'], '[dis]/[dis~]-1', PCT)
da.note('Segment split of disbursement uses the housing share disclosed in the RHP (7.9%, 4.3%, 4.2%).')
da.gap()
da.sec('2. AUM roll-forward: opening + disbursement - repayments and write-offs')
aum_h = {'m': [14437.87, 14902.07, 21093.22], 'h': [2033.74, 2272.39, 2724.56]}
runoff = {'m': [0.825, 0.800, 0.790], 'h': [0.180, 0.170, 0.170]}
for k, n in SEG:
    da.row('ro_' + k, f'{n} - run-off, % of opening AUM', [None, f'([a_{k}~]+[d_{k}]-[a_{k}])/[a_{k}~]', f'([a_{k}~]+[d_{k}]-[a_{k}])/[a_{k}~]'], runoff[k], PCT)
    da.row('a_' + k, f'{n} - closing AUM', aum_h[k], f'[a_{k}~]*(1-[ro_{k}])+[d_{k}]')
da.row('aum', 'Total AUM (on-book + off-book)', '[a_m]+[a_h]', '[a_m]+[a_h]', bold=True)
da.row('aumg', 'AUM growth', [0.8245, '[aum]/[aum~]-1', '[aum]/[aum~]-1'], '[aum]/[aum~]-1', PCT)
da.row('avgaum', 'Average AUM (opening-closing)', [12749.91, avg('aum'), avg('aum')], avg('aum'))
da.row('onb', 'On-book share of AUM', ['[gl]/[aum]'] * 3, [0.895, 0.890, 0.890], PCT)
da.row('gl', 'Gross on-book loans', [14187.02, 15021.05, 21141.27], '[aum]*[onb]', bold=True)
da.note('FY24A growth and average AUM are the RHP figures; they include the Chaitanya acquisition of November 2023.')
da.gap()
da.sec('3. AUM mix')
for k, n in SEG:
    da.row('m_' + k, n, f'[a_{k}]/[aum]', f'[a_{k}]/[aum]', PCT)
da.gap()
da.sec('4. Franchise')
da.row('br', 'Branches', [1840, 2065, 2253], '[br~]+[bradd]', INT)
da.row('bradd', 'Branch additions', [None, '[br]-[br~]', '[br]-[br~]'], [250, 220, 200], INT)
da.row('fo', 'Field officers', [11883, 15378, 16583], '[fo~]*(1+[fog])', INT)
da.row('fog', 'Field officer growth', [None, '[fo]/[fo~]-1', '[fo]/[fo~]-1'], [0.14, 0.13, 0.12], PCT)
da.row(None, 'AUM per branch', '[aum]/[br]', '[aum]/[br]')
da.note('Drivers: H1FY27 disbursements were Rs 10,352 cr (+41% YoY) and AUM Rs 25,933 cr (+44% YoY, against a weak base). FY27E AUM growth of about 30% assumes slower second-half momentum; '
        '24% and 22% follow, close to the industry report projection of 20-22% for NBFC-MFIs.', 40)

# ------------------------------------------------------------------ Segment Profile (drivers)
sp.head('Drivers')
sp.sec('1. Yield')
sp.row('yld', 'Interest on loans / average AUM', ['[PL.il]/[Disbursement-AUM.avgaum]'] * 3, [0.205, 0.199, 0.195], PCT, bold=True)
sp.note('17.0% FY24, 18.5% FY25, 18.0% FY26 and 21.0% annualised in H1FY27. A step-down is assumed for price competition and a fuller book after the recovery.')
sp.gap()
sp.sec('2. Treasury income')
sp.row('tr', 'Cash, bank balances and investments (closing)', '[BS.cash]+[BS.inv]', '[BS.cash]+[BS.inv]')
sp.row('try', 'Treasury yield (forecast: on opening balance, avoids circularity)', [None, '[PL.tr_int]/AVERAGE([tr~],[tr])', '[PL.tr_int]/AVERAGE([tr~],[tr])'], [0.030, 0.050, 0.055], PCT)
sp.gap()
sp.sec('3. Borrowing mix and cost (drives finance cost)')
sp.row('mx_ncd', 'Debt securities + subordinated debt share of borrowings', '[bncd]/[BS.bor]', [0.130, 0.140, 0.150], PCT)
sp.row('bncd', 'Debt securities + subordinated debt (closing)', [1073.63, 1022.49, 2938.07], '[BS.bor]*[mx_ncd]')
sp.row('btl', 'Term loans from banks and others (closing)', [11843.65, 10965.88, 15675.19], '[BS.bor]-[bncd]')
sp.row('c_ncd', 'Cost - debt securities + subordinated debt', [None, f"[PL.f_ncd]/{avg('bncd')}", f"[PL.f_ncd]/{avg('bncd')}"], [0.0950, 0.0950, 0.0950], PCT)
sp.row('c_tl', 'Cost - term loans', [None, f"[PL.f_tl]/{avg('btl')}", f"[PL.f_tl]/{avg('btl')}"], [0.0850, 0.0850, 0.0840], PCT)
sp.row('cof', 'Blended cost of borrowings (ex lease and other)', [None, f"([PL.fc]-[PL.f_lease])/{avg('BS.bor')}", f"([PL.fc]-[PL.f_lease])/{avg('BS.bor')}"], f"([PL.fc]-[PL.f_lease])/{avg('BS.bor')}", PCT, bold=True)
sp.row(None, 'Spread: loan yield on AUM less cost of borrowings', [None, '[yld]-[cof]', '[yld]-[cof]'], '[yld]-[cof]', PCT)
sp.note('Incremental borrowing cost was 9.60% FY24, 9.25% FY25, 8.27% FY26 and 7.75% in H1FY27 (RHP). No further fall is assumed; 84% of borrowings are floating rate.')
sp.gap()
sp.sec('4. Fee, cost and tax drivers')
sp.row('fee_r', 'Fee income / average AUM', '[PL.fee]/[Disbursement-AUM.avgaum]', [0.0027, 0.0027, 0.0027], PCT)
sp.row('dg_v', 'Gain on direct assignment (Rs crore)', '[PL.dg]', [200.0, 240.0, 290.0])
sp.row('opx_r', 'Operating expense (employee + D&A + other) / average AUM', '[PL.opx]/[Disbursement-AUM.avgaum]', [0.0700, 0.0665, 0.0640], PCT)
sp.row('emp_s', 'Employee share of operating expense', '[PL.emp]/[PL.opx]', [0.640, 0.640, 0.640], PCT)
sp.row('dep_s', 'D&A share of operating expense', '[PL.dep]/[PL.opx]', [0.022, 0.022, 0.022], PCT)
sp.row('tax_r', 'Effective tax rate', '[PL.tax]/[PL.pbt]', [0.253, 0.253, 0.253], PCT)
sp.note('Operating expense was 7.13% of average AUM in FY26 and 3.65% (not annualised) in H1FY27, including a credit guarantee fee and higher ESOP cost. Gradual operating leverage assumed; no guidance in the offer documents.')
sp.gap()
sp.sec('5. Balance sheet drivers')
sp.row('bor_r', 'Borrowings / gross on-book loans', '[BS.bor]/[Disbursement-AUM.gl]', [0.800, 0.800, 0.800], PCT)
sp.row('inv_r', 'Investments / gross loans', '[BS.inv]/[Disbursement-AUM.gl]', [0.020, 0.020, 0.020], PCT)
sp.row('fa_r', 'Property, plant and equipment / gross loans', '[BS.a_ppe]/[Disbursement-AUM.gl]', [0.0032, 0.0030, 0.0028], PCT)
sp.row('oa_r', 'Other assets excl. deferred tax / gross loans', '([BS.oa]-[BS.a_dta])/[Disbursement-AUM.gl]', [0.0180, 0.0180, 0.0180], PCT)
sp.row('ol_r', 'Other liabilities and provisions / gross loans', '[BS.ol]/[Disbursement-AUM.gl]', [0.0200, 0.0200, 0.0200], PCT)


# ------------------------------------------------------------------ PL (house layout)
def yoy(sh, label, key):
    sh.row(None, label, [None, f'[{key}]/[{key}~]-1', f'[{key}]/[{key}~]-1'], f'[{key}]/[{key}~]-1', PCT)


def same(sh, key, label, tmpl, fmt=NUM, bold=False):
    sh.row(key, label, tmpl, tmpl, fmt, bold)


pl.head('Rs crore')
pl.sec('1. Interest Income & Expense')
pl.row('il', 'Interest on loans', [2172.653, 3119.701, 3687.680], '[Segment Profile.yld]*[Disbursement-AUM.avgaum]')
pl.row('tr_int', 'Interest on deposits, reverse repo and investments', [37.149, 41.260, 54.837], '[Segment Profile.try]*[Segment Profile.tr~]')
same(pl, 'int', 'Total Interest Income', '[il]+[tr_int]', bold=True)
yoy(pl, 'Interest Income Growth (%, YoY)', 'int')
pl.row('f_tl', 'Interest on term loans (banks and others)', [825.793, 1099.832, 1100.335], f"[Segment Profile.c_tl]*{avg('Segment Profile.btl')}")
pl.row('f_ncd', 'Interest on debt securities and subordinated debt', [110.585, 123.193, 126.917], f"[Segment Profile.c_ncd]*{avg('Segment Profile.bncd')}")
pl.row('f_lease', 'Interest on lease liabilities and other borrowing costs', [30.695, 17.602, 18.784], [20.0, 22.0, 24.0])
same(pl, 'fc', 'Finance Costs', '[f_tl]+[f_ncd]+[f_lease]', bold=True)
yoy(pl, 'Finance Costs Growth (%, YoY)', 'fc')
same(pl, 'nii', 'Net Interest Income (NII = Interest Income - Finance Costs)', '[int]-[fc]', bold=True)
yoy(pl, 'NII Growth (%, YoY)', 'nii')
pl.gap()
pl.sec('2. Non-Interest & Other Income')
pl.row('fee', 'Fees & Commission Income', [13.564, 10.875, 49.549], '[Segment Profile.fee_r]*[Disbursement-AUM.avgaum]')
pl.row('fvg', 'Net Gain / (Loss) on Fair Value Changes', [19.770, 32.548, -4.554], [-10.0, 0.0, 0.0])
pl.row('dg', 'Net Gain on Derecognition (direct assignment)', [186.090, 236.649, 328.845], '[Segment Profile.dg_v]')
pl.row('oi', 'Other Income (mainly recoveries of written-off loans)', [35.974, 52.985, 67.930], [70.0, 75.0, 85.0])
same(pl, 'nonint', 'Total Non-Interest & Other Income', '[fee]+[fvg]+[dg]+[oi]', bold=True)
yoy(pl, 'Non-Interest & Other Income Growth (%, YoY)', 'nonint')
pl.gap()
same(pl, 'nti', 'Net Total Income (NTI = NII + Non-Interest Income)', '[nii]+[nonint]', bold=True)
yoy(pl, 'Net Total Income Growth (%, YoY)', 'nti')
same(pl, 'ti', 'Memo: Total Income (net of fair value loss)', '[int]+[nonint]')
pl.gap()
pl.sec('3. Operating Expenses')
pl.row('emp', 'Employee Benefits Expense', [409.393, 741.979, 942.183], '[opx]*[Segment Profile.emp_s]')
pl.row('dep', 'Depreciation and Amortisation', [16.192, 26.866, 32.263], '[opx]*[Segment Profile.dep_s]')
pl.row('oth', 'Other Expenses', [203.537, 371.467, 486.725], '[opx]-[emp]-[dep]')
pl.row('opx', 'Total Operating Expenditure', '[emp]+[dep]+[oth]', '[Segment Profile.opx_r]*[Disbursement-AUM.avgaum]', bold=True)
yoy(pl, 'Operating Expenditure Growth (%, YoY)', 'opx')
same(pl, 'ci', 'Cost to Net Total Income (%)', '[opx]/[nti]', PCT)
same(pl, None, 'Opex / Average AUM (%)', '[opx]/[Disbursement-AUM.avgaum]', PCT)
pl.gap()
same(pl, 'ppop', 'Pre-Provisioning Operating Profit (PPOP = NTI - Opex)', '[nti]-[opx]', bold=True)
yoy(pl, 'PPOP Growth (%, YoY)', 'ppop')
pl.gap()
pl.row('imp', 'Impairment on Financial Instruments (credit cost)', [415.965, 527.913, 622.754], '[Asset Quality.cc]*[Disbursement-AUM.avgaum]', bold=True)
pl.row(None, '  of which: loans and other balances written off', [322.585, 477.984, 647.629])
pl.row(None, '  of which: ECL charge / (release), incl. other assets', [93.380, 49.929, -24.875])
yoy(pl, 'Impairment Growth (%, YoY)', 'imp')
pl.row(None, 'Credit Cost (%) = Impairment / Average AUM', '[Asset Quality.cc]', '[Asset Quality.cc]', PCT)
pl.gap()
same(pl, 'pbt', 'Profit Before Tax (PBT = PPOP - Impairment)', '[ppop]-[imp]', bold=True)
yoy(pl, 'PBT Growth (%, YoY)', 'pbt')
pl.row('pbt_r', 'Memo: Profit Before Tax as reported', [453.040, 585.156, 854.326])
pl.row(None, 'CHECK: model PBT - reported (rounding only)', ['ROUND([pbt]-[pbt_r],0)'] * 3, None, RS)
pl.row('ctax', 'Current Tax (forecast: total tax charge)', [132.772, 168.631, 200.832], '[tax]')
pl.row('dtax', 'Deferred Tax charge / (credit)', [-24.870, -28.857, 4.095], [0, 0, 0])
pl.row('tax', 'Total Tax Expense', ['[ctax]+[dtax]'] * 3, '[pbt]*[Segment Profile.tax_r]', bold=True)
same(pl, None, 'Effective Tax Rate (%)', '[tax]/[pbt]', PCT)
pl.gap()
same(pl, 'pat', 'Profit After Tax (PAT = PBT - Tax)', '[pbt]-[tax]', bold=True)
pl.row('pat_r', 'Memo: Profit After Tax as reported', [345.138, 445.382, 649.399])
pl.row(None, 'CHECK: model PAT - reported (rounding only)', ['ROUND([pat]-[pat_r],0)'] * 3, None, RS)
pl.row('patg', 'PAT Growth (%, YoY)', [None, '[pat]/[pat~]-1', '[pat]/[pat~]-1'], '[pat]/[pat~]-1', PCT)
pl.row('oci', 'Other Comprehensive Income (net of tax)', [-2.515, -2.557, 11.467], [0, 0, 0])
same(pl, None, 'Total Comprehensive Income', '[pat]+[oci]', bold=True)
pl.gap()
pl.sec('4. Dividend and Per-Share Data')
pl.row('dps', 'Equity Dividend Per Share (Rs, FV Rs 10)', [0, 0, 0], [0, 0, 0], RS)
same(pl, 'divt', 'Equity Dividend for the Year (Rs crore)', '[dps]*[shc]')
same(pl, None, 'Payout Ratio (% of PAT)', '[divt]/[pat]', PCT)
# FY24A/25A counts include shares pending issue (and FY24A preference shares), back-derived from the RHP NAV per share
pl.row('shc', 'Period-end Shares Outstanding (crore, fully diluted)', [58.2979, 71.0109, 80.5510], ['80.3077+[IPO Valuation.newsh@B]', '[shc~]', '[shc~]'], RS)
pl.row('shw', 'Weighted Average Shares (crore)', [47.87, 54.45, 70.82], ['80.3077+[IPO Valuation.newsh@B]*[IPO Valuation.wt@B]', '[shc]', '[shc]'], RS)
pl.row('eps', 'EPS (Rs) - reported basic (A) / PAT / weighted shares (E)', [7.21, 8.18, 9.17], '[pat]/[shw]', RS, bold=True)
yoy(pl, 'EPS Growth (%, YoY)', 'eps')
pl.note('IPO shares assumed allotted on 21-Dec-2026; pre-issue count 80.31 crore. A CCPS dividend of Rs 110.9 cr was paid in FY25; no equity dividend is assumed. Forecast drivers sit on the Segment Profile and Asset Quality tabs.')


# ------------------------------------------------------------------ BS (house layout, detailed)
def split(sh, key, label, hist, total, bold=False):
    """Forecast sub-line = forecast total x the line's FY26A share of that total."""
    sh.row(key, label, hist, f'[{total}]*[{key}@D]/[{total}@D]', NUM, bold)


bs.head('Rs crore')
bs.sec('Liabilities & Equity')
bs.row('sc', 'Equity Share Capital (FV Rs 10)', [212.046, 492.275, 803.077], ['[sc~]+[IPO Valuation.newsh@B]*10', '[sc~]', '[sc~]'])
bs.row('scp', 'Shares Pending Issuance (amalgamation)', [210.133, 215.560, 0], [0, 0, 0])
bs.row('ccps', 'Compulsorily Convertible Preference Shares', [1100.0, 0, 0], [0, 0, 0])
bs.row('sprem', 'Securities Premium', [409.868, 2780.515, 3185.292], '[sprem~]+[ipo]')
bs.row('statr', 'Statutory Reserve (RBI / NHB)', [210.211, 301.499, 432.771], '[statr~]+0.2*[PL.pat]')
bs.row('esop', 'Share Based Payment and Impairment Reserves', [4.755, 5.743, 13.390], '[esop~]')
bs.row('re', 'Retained Earnings', [395.158, 638.042, 1156.156], '[re~]+0.8*[PL.pat]-[PL.divt]')
bs.row('merg', 'Amalgamation Adjustment Deficit Reserve', [-172.483, -861.787, -861.787], '[merg~]')
bs.row('othr', 'Other Reserves (OCI, hedge)', [0.118, -2.128, 9.108], '[othr~]')
same(bs, 'oe', 'Reserves & Other Equity', '[sprem]+[statr]+[esop]+[re]+[merg]+[othr]', bold=True)
same(bs, 'nw', 'Net Worth', '[sc]+[scp]+[ccps]+[oe]', bold=True)
bs.row('ipo', 'Memo: IPO premium net of issue costs', [0, 0, 0], ['[IPO Valuation.fresh@B]-[IPO Valuation.cost@B]-[IPO Valuation.newsh@B]*10', 0, 0])
bs.gap()
bs.row('b_ncd', 'Debt Securities (NCDs)', [430.524, 390.240, 2318.912], '[Segment Profile.bncd]*[b_ncd@D]/[Segment Profile.bncd@D]')
bs.row('b_sub', 'Subordinated Liabilities', [643.108, 632.252, 619.161], '[Segment Profile.bncd]-[b_ncd]')
bs.row('b_bank', 'Term Loans from Banks', [9431.598, 9615.573, 14470.506], '[Segment Profile.btl]*[b_bank@D]/[Segment Profile.btl@D]')
bs.row('b_fi', 'Term Loans from Others', [2412.052, 1350.306, 1204.684], '[Segment Profile.btl]-[b_bank]')
bs.row('bor', 'Total Borrowings', ['[b_ncd]+[b_sub]+[b_bank]+[b_fi]'] * 3, '[Segment Profile.bor_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
split(bs, 'l_tp', 'Trade and Other Payables', [27.912, 38.305, 80.140], 'ol')
split(bs, 'l_fin', 'Other Financial Liabilities (incl. assigned-portfolio payable)', [291.688, 243.367, 303.482], 'ol')
split(bs, 'l_lease', 'Lease Liabilities', [24.695, 21.105, 24.074], 'ol')
split(bs, 'l_tax', 'Current Tax Liabilities', [1.961, 4.070, 4.058], 'ol')
split(bs, 'l_prov', 'Provisions', [35.615, 48.552, 56.800], 'ol')
split(bs, 'l_non', 'Other Non-Financial Liabilities', [12.719, 20.341, 17.559], 'ol')
bs.row('ol', 'Other Liabilities & Provisions', ['[l_tp]+[l_fin]+[l_lease]+[l_tax]+[l_prov]+[l_non]'] * 3, '[Segment Profile.ol_r]*[Disbursement-AUM.gl]', bold=True)
same(bs, 'tle', 'Total Liabilities & Equity', '[nw]+[bor]+[ol]', bold=True)
bs.gap()
bs.sec('Assets')
same(bs, 'gl', 'Gross Loans (on-book)', '[Disbursement-AUM.gl]')
same(bs, 'less', 'Less: Impairment Loss Allowance (ECL)', '[Asset Quality.ecl]')
bs.row('loans', 'Loans (Net Advances, net of ECL)', [13541.432, 14334.248, 20476.762], '[gl]-[less]', bold=True)
bs.row('inv', 'Investments', [66.998, 94.739, 179.997], '[Segment Profile.inv_r]*[Disbursement-AUM.gl]', bold=True)
bs.gap()
bs.row('a_ppe', 'Property, Plant & Equipment (incl. right-of-use)', [62.191, 64.025, 67.968], '[Segment Profile.fa_r]*[Disbursement-AUM.gl]')
bs.row('a_int', 'Intangible Assets (incl. under development)', [5.992, 23.344, 34.427], '[a_int~]')
same(bs, 'fa', 'Fixed Assets (incl. intangibles)', '[a_ppe]+[a_int]', bold=True)
bs.gap()
split_oa = lambda k, n, h: bs.row(k, n, h, f'([oa]-[a_dta])*[{k}@D]/([oa@D]-[a_dta@D])')
split_oa('a_der', 'Derivative Financial Instruments', [0, 5.401, 25.691])
split_oa('a_rec', 'Receivables', [8.705, 5.776, 12.606])
split_oa('a_ofa', 'Other Financial Assets (incl. interest-spread receivable)', [242.011, 258.027, 307.138])
split_oa('a_ctx', 'Current Tax Assets', [8.294, 36.858, 25.594])
bs.row('a_dta', 'Deferred Tax Assets', [142.232, 171.881, 163.959], [180, 200, 220])
split_oa('a_onf', 'Other Non-Financial Assets', [47.224, 59.337, 95.403])
bs.row('oa', 'Other Assets', ['[a_der]+[a_rec]+[a_ofa]+[a_ctx]+[a_dta]+[a_onf]'] * 3, '[Segment Profile.oa_r]*[Disbursement-AUM.gl]+[a_dta]', bold=True)
bs.gap()
split(bs, 'a_cash', 'Cash and Cash Equivalents', [1441.953, 728.960, 2145.146], 'cash')
split(bs, 'a_obb', 'Other Bank Balances', [114.646, 151.234, 302.692], 'cash')
bs.row('cash', 'Cash & Bank Balances (forecast: balancing item)', ['[a_cash]+[a_obb]'] * 3, '[tle]-[loans]-[inv]-[fa]-[oa]', bold=True)
bs.gap()
same(bs, 'ta', 'Total Assets', '[loans]+[inv]+[fa]+[oa]+[cash]', bold=True)
same(bs, 'iea', 'Interest Earning Assets = Net Loans + Investments', '[loans]+[inv]')
bs.row('ta_r', 'Memo: reported Total Assets', [15681.678, 15933.830, 23837.383])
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
for n, k in [('Bank term loans', 'b_bank'), ('Term loans from others', 'b_fi'), ('Debt securities', 'b_ncd'), ('Subordinated debt', 'b_sub')]:
    same(bs, None, n, f'[{k}]/[bor]', PCT)

# ------------------------------------------------------------------ Asset quality
aq.head('Rs crore')
aq.row('g3r', 'Gross Stage 3 (GNPA) %', '[s3]/[Disbursement-AUM.gl]', [0.0130, 0.0170, 0.0180], PCT)
aq.row('g2r', 'Stage 2 %', '[s2]/[Disbursement-AUM.gl]', [0.0075, 0.0095, 0.0100], PCT)
aq.row('s1', 'Stage 1 gross loans', [13792.777, 14411.899, 20705.620], '[Disbursement-AUM.gl]-[s2]-[s3]')
aq.row('s2', 'Stage 2 gross loans', [110.293, 257.790, 146.118], '[Disbursement-AUM.gl]*[g2r]')
aq.row('s3', 'Stage 3 gross loans', [283.948, 351.359, 289.535], '[Disbursement-AUM.gl]*[g3r]')
aq.row('c1', 'Stage 1 ECL coverage', '[p1]/[s1]', [0.0215, 0.0215, 0.0215], PCT)
aq.row('c2', 'Stage 2 ECL coverage', '[p2]/[s2]', [0.1800, 0.2500, 0.2500], PCT)
aq.row('c3', 'Stage 3 provision coverage (PCR)', '[p3]/[s3]', [0.6200, 0.6200, 0.6200], PCT)
aq.row('p1', 'ECL - Stage 1', [374.133, 329.385, 445.471], '[s1]*[c1]')
aq.row('p2', 'ECL - Stage 2', [46.393, 105.305, 30.547], '[s2]*[c2]')
aq.row('p3', 'ECL - Stage 3', [225.060, 252.110, 188.493], '[s3]*[c3]')
aq.row('ecl', 'Total ECL', '[p1]+[p2]+[p3]', '[p1]+[p2]+[p3]', bold=True)
aq.row('nnpa', 'Net Stage 3 (NNPA) %', '([s3]-[p3])/([Disbursement-AUM.gl]-[p3])', '([s3]-[p3])/([Disbursement-AUM.gl]-[p3])', PCT)
aq.row('cc', 'Credit cost / average AUM', ['[PL.imp]/[Disbursement-AUM.avgaum]'] * 3, [0.0200, 0.0240, 0.0250], PCT)
aq.row('wo', 'Implied net write-off (charge less ECL build)', [None, '[PL.imp]-([ecl]-[ecl~])', '[PL.imp]-([ecl]-[ecl~])'], '[PL.imp]-([ecl]-[ecl~])')
aq.row(None, 'Net write-off / average AUM', [None, '[wo]/[Disbursement-AUM.avgaum]', '[wo]/[Disbursement-AUM.avgaum]'], '[wo]/[Disbursement-AUM.avgaum]', PCT)
aq.note('H1FY27 credit cost was 1.73% annualised and gross Stage 3 1.12%. FY24A-26A ran at 3.0-3.3% through the industry stress from September 2024. FY28E-29E allow for a normal cycle on a largely unsecured book; '
        'the MFI peer average reached 5.84% in FY25.', 30)

# ------------------------------------------------------------------ Capital
ca.head('Rs crore')
ca.row('ratio', 'Tier I capital / consolidated net worth', '[t1]/[BS.nw]', [0.80, 0.80, 0.80], PCT)
ca.row('t1', 'Tier I capital', [1873.564, 3111.258, 3912.120], '[BS.nw]*[ratio]')
ca.row('t2', 'Tier II capital', [545.732, 422.470, 50.778], [180, 180, 180])
ca.row('rwr', 'Risk weighted assets / consolidated total assets', '[rwa]/[BS.ta]', [0.79, 0.79, 0.79], PCT)
ca.row('rwa', 'Risk weighted assets', [12568.511, 13421.407, 17137.375], '[BS.ta]*[rwr]')
ca.row('crar', 'CRAR %', '([t1]+[t2])/[rwa]', '([t1]+[t2])/[rwa]', PCT, bold=True)
ca.row('lev', 'Total assets / net worth (x)', '[BS.ta]/[BS.nw]', '[BS.ta]/[BS.nw]', X)
ca.row('de', 'Debt / equity (x)', '[BS.bor]/[BS.nw]', '[BS.bor]/[BS.nw]', X)
ca.note('Minimum CRAR 15%. Sep-26 actual: CRAR 22.0% (Tier I 21.0%) for the company, 28.4% for the housing subsidiary. The fresh issue augments Tier I. Forecast ratios are a proxy built from consolidated figures.')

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
BAL = [('r_sc', 'Equity Capital', '([BS.sc]+[BS.scp]+[BS.ccps])'), ('r_oe', 'Reserves & Other Equity', '[BS.oe]'), ('r_nw', 'Net Worth', '[BS.nw]'),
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
prior('r_cof', 'Cost of Funds (%, finance cost ex lease / average borrowings)', '[Segment Profile.cof]')
prior(None, 'Spread (%) = Yield on Advances - Cost of Funds', '[r_ya]-[r_cof]')
prior('r_nim', 'NIM (%) = NII / average Interest Earning Assets', f"[PL.nii]/{avg('BS.iea')}")
prior(None, 'NTI / average Total Assets (%)', f"[PL.nti]/{avg('BS.ta')}")
rt.row('r_yld', 'Company basis: Loan interest / average AUM (%)', '[Segment Profile.yld]', '[Segment Profile.yld]', PCT)
prior(None, 'Company basis: Spread on AUM (%)', '[r_yld]-[r_cof]')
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
prior('r_roae', 'ROAE (%) = PAT / average Net Worth', f"[PL.pat]/{avg('BS.nw')}", first=0.1812)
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
prior('roe', 'ROAE (%) = ROAA x Leverage', '[roa]*[lev]', first=0.1812, bold=True)
rt.note('FY24A RoE is the RHP figure; other FY24A averages need the FY23 balance sheet, which is not in the model. FY25A onwards use opening-closing averages.')

# ------------------------------------------------------------------ IPO valuation
iv.ws.column_dimensions['A'].width = 62
iv.head('Offer', ['Value'])


def one(key, label, val, fmt=NUM, bold=False):
    isf = isinstance(val, str) and '[' in val
    iv.row(key, label, [val], None, fmt, bold, cols=['B'])
    if not isf:
        iv.ws[f'B{iv.k[key]}'].fill = INFILL


one('floor', 'Floor price (Rs)', 104, RS)
one('cap', 'Cap price (Rs)', 110, RS)
one('price', 'Price assumed for share issue (Rs)', 110, RS)
one('fresh', 'Fresh issue (Rs crore)', 1365)
one('cost', 'Issue costs borne by company (Rs crore, assumed 4% - not yet disclosed)', 55)
one('newsh', 'New shares (crore)', '[fresh]/[price]', RS)
one('wt', 'Fraction of FY27 the new shares are outstanding', 0.28, RS)
one('ofs', 'Offer for sale (Rs crore)', 750)
one('mcap', 'Post-issue market cap at price (Rs crore)', '[price]*[PL.shc@E]', bold=True)
iv.gap()
YH = ['FY26A', 'FY27E', 'FY28E', 'FY29E']
for label, px in [('Multiples at floor Rs 104', 'floor'), ('Multiples at cap Rs 110', 'cap')]:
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
for m in [1.0, 1.25, 1.5, 1.75, 2.0]:
    r = iv.r
    iv.row(None, f'At {m:.2f}x', [m, '=B%d*%s' % (r, '[BS.abvps@F]'), '=C%d/%s-1' % (r, '[cap@B]')], None, X, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = RS
    iv.ws[f'D{r}'].number_format = PCT
iv.note('A sensitivity only; no target price or recommendation is set in this model.')
iv.gap()
iv.head('Sensitivity of FY28E PAT', ['PAT change (Rs cr)', '% of FY28E PAT', 'RoE change'])
for n, size, sign, base in [('Loan yield +25 bp', 0.0025, '', '[Disbursement-AUM.avgaum@F]'), ('Cost of borrowings +25 bp', 0.0025, '-', 'AVERAGE([BS.bor@E],[BS.bor@F])'),
                            ('Credit cost +25 bp', 0.0025, '-', '[Disbursement-AUM.avgaum@F]'), ('Credit cost +200 bp (a repeat of a stress year)', 0.02, '-', '[Disbursement-AUM.avgaum@F]'),
                            ('Opex ratio +25 bp', 0.0025, '-', '[Disbursement-AUM.avgaum@F]')]:
    r = iv.r
    iv.row(None, n, ['=%s%s*%s*(1-[Segment Profile.tax_r@F])' % (sign, size, base), '=B%d/[PL.pat@F]' % r, '=B%d/AVERAGE([BS.nw@E],[BS.nw@F])' % r], None, NUM, cols=['B', 'C', 'D'])
    iv.ws[f'C{r}'].number_format = PCT
    iv.ws[f'D{r}'].number_format = PCT

# ------------------------------------------------------------------ Half-yearly
HH = ['H1FY26A', 'H2FY26A', 'H1FY27A', 'H2FY27E (implied)']
HC = ['B', 'C', 'D', 'E']
hy.head('Rs crore', HH)


def hrow(key, label, h1p, fyref, h1, h2f, fmt=NUM, bold=False):
    hy.row(key, label, [h1p, fyref, h1, h2f], None, fmt, bold, cols=HC)


for k, n, h1p, h1, src in [('il', 'Interest on loans', 1655.625, 2607.694, '[PL.il@{y}]'),
                           ('oin', 'Other income lines', 162.310, 193.650, '([PL.ti@{y}]-[PL.il@{y}])'),
                           ('fc', 'Finance costs', 576.289, 785.043, '[PL.fc@{y}]'),
                           ('opx', 'Operating expenses', 672.017, 907.750, '[PL.opx@{y}]'),
                           ('imp', 'Impairment', 360.810, 214.707, '[PL.imp@{y}]'),
                           ('tax', 'Tax', 50.218, 198.838, '[PL.tax@{y}]')]:
    hrow(k, n, h1p, '%s-[%s@B]' % (src.format(y='D'), k), h1, '%s-[%s@D]' % (src.format(y='E'), k))
for c_key, n, f in [('ppop', 'PPOP', '[il]+[oin]-[fc]-[opx]'), ('pat', 'Profit after tax', '[il]+[oin]-[fc]-[opx]-[imp]-[tax]')]:
    hy.row(c_key, n, [f] * 4, None, NUM, True, cols=HC)
hy.gap()
hrow('dis', 'Disbursements', 7325.660, '[Disbursement-AUM.dis@D]-[dis@B]', 10352.024, '[Disbursement-AUM.dis@E]-[dis@D]')
hrow('aum', 'AUM (closing)', 18062.327, '[Disbursement-AUM.aum@D]', 25932.668, '[Disbursement-AUM.aum@E]')
hrow('avg', 'Average AUM (half-year)', '([Disbursement-AUM.aum@C]+[aum])/2', '([aum~]+[aum])/2', '([aum~]+[aum])/2', '([aum~]+[aum])/2')
for n, f in [('Loan interest / average AUM (annualised)', '2*[il]/[avg]'), ('Opex / average AUM (annualised)', '2*[opx]/[avg]'), ('Credit cost (annualised)', '2*[imp]/[avg]'), ('PAT / average AUM (annualised)', '2*[pat]/[avg]')]:
    hy.row(None, n, [f] * 4, None, PCT, cols=HC)
hy.row(None, 'PAT growth over same half of prior year', [None, None, '[pat]/[pat@B]-1', '[pat]/[pat@C]-1'], None, PCT, cols=HC)
hy.note('H2FY27E is the FY27E forecast less the H1FY27 actual; use it to judge whether the full-year forecast is realistic.')

# ------------------------------------------------------------------ Executive summary
es.ws.merge_cells('A2:G2')
es.ws['A2'] = 'Built from the RHP dated 10-Dec-2026. FY24A-FY26A are restated actuals; FY27E-FY29E are our estimates. The company gives no guidance in the offer documents.'
es.ws['A2'].font = font(italic=True, color='595959')
es.r = 4
es.sec('1. Snapshot')
for a, b in [('Business', 'Second largest NBFC-MFI by microfinance AUM; affordable housing and LAP through Svatantra Micro Housing Finance'),
             ('Franchise', '2,410 branches, 23 states and union territories, 44.2 lakh active borrowers, 52 lenders (Sep-26)'),
             ('AUM', 'Rs 25,933 cr at Sep-26, +44% YoY; microfinance 88%, housing and LAP 12%'),
             ('Asset quality', 'Gross Stage 3 1.12%, net 0.43%, coverage 62% (Sep-26)'),
             ('Capital / rating', 'CRAR 22.0% (Tier I 21.0%); CRISIL and CARE AA / Stable'),
             ('Ownership', 'Promoters Ananya Birla and Antimatter Media 59.97%; Violicina (Advent) 28.02%; Multiples funds 11.45%'),
             ('Offer', 'Rs 104-110; fresh Rs 1,365 cr + offer for sale Rs 750 cr; 16-18 Dec 2026')]:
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
# FY24A average-based summary rows have no prior year
for row in es.ws.iter_rows(min_col=1, max_col=2):
    if row[0].value == 'NIM (on average interest earning assets)' or row[0].value == 'RoA':
        es.pending = [p for p in es.pending if p[0].coordinate != row[1].coordinate]

resolve()
for ws in wb.worksheets:
    ws.freeze_panes = 'B4'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print('saved', OUT)
