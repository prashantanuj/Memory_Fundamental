import openpyxl, json, os, datetime as dt
S = os.path.dirname(os.path.abspath(__file__))
A = 'D:/AI Work/'
out = {}


def rows(f, tab):
    return [list(r) for r in openpyxl.load_workbook(f, data_only=True, read_only=True)[tab].iter_rows(values_only=True)]


num = lambda v: float(v) if isinstance(v, (int, float)) or (isinstance(v, str) and v.replace('.', '', 1).replace('-', '', 1).isdigit()) else None
ym = lambda d: (d if isinstance(d, str) else d.strftime('%Y-%m-%d'))[:7]
# ---- lending and deposit rates
mc = A + 'Banking Industry Data/1 Master Workbooks/Banks MCLR (new).xlsx'
h = rows(mc, 'Rates History')
hh = []
for r in h[4:]:
    if r[0] is None or not str(r[0])[:4].isdigit():
        continue
    hh.append([ym(r[0])] + [num(x) for x in r[1:46]])
out['rates'] = hh
ch = rows(mc, 'Charts')
blk = {}
for name, a, b in [('os', 3, 15), ('fresh', 25, 37), ('tdos', 47, 59), ('tdfresh', 69, 81), ('mclr_psb', 91, 103), ('mclr_pvt', 113, 125)]:
    blk[name] = [[ym(r[0])] + [num(x) for x in r[1:4]] for r in ch[a - 1:b] if r[0] is not None and str(r[0])[:2] == '20']
out['blk'] = blk
out['bench'] = [[ym(r[0])] + [num(x) for x in r[1:13]] for r in rows(mc, 'Benchmark Share')[4:] if r[0]]
out['mclr_rows'] = [[str(x) if isinstance(x, dt.datetime) else x for x in r[:20]] for r in rows(mc, 'MCLR')]
# ---- system credit / deposits
sc = rows(A + 'Banking Industry Data/1 Master Workbooks/SCB Fortnightly data (new).xlsx', 'Month-end')
out['sys'] = [[ym(r[0])] + [num(x) for x in r[1:8]] for r in sc[2:] if r[0] is not None and str(r[0])[:2] == '20']
out['sys_hdr'] = [str(x) for x in sc[1] if x is not None]
# ---- quarterly review sheet, 9 PSBs
rv = A + 'Result Review/Review sheet - All Banks.xlsx'
Q = ['Q3FY25', 'Q4FY25', 'Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'Q2FY27']
NAMES = ['SBI', 'Bank of Baroda', 'PNB', 'Canara Bank', 'Union Bank', 'Bank of India', 'Indian Bank', 'Central Bank', 'Bank of Mahara']
rev = {}
for tab in ['NIM', 'CASA', 'Deposits', 'CD Ratio', 'Advances', 'GNPA', 'NNPA', 'PCR 2', 'CET 1', 'CAR', 'Slippages']:
    R = rows(rv, tab)
    hdr = next(r for r in R[:6] if 'Q2FY27' in r)
    cols = [hdr.index(q) for q in Q if q in hdr]
    d = {}
    for n in NAMES:
        r = next((r for r in R if r and isinstance(r[0], str) and r[0].strip().startswith(n)), None)
        if r:
            d[n] = [num(r[c]) for c in cols]
            if tab in ('GNPA', 'NNPA') and len(r) > 34:
                d[n + '|rep'] = [num(r[33]), num(r[34])]
    rev[tab] = d
    if tab == 'NIM':
        for r in R[34:42]:
            if r and r[0] in ('Public', 'Private'):
                hdr2 = next(x for x in R[34:37] if 'Q2FY27' in x)
                rev['NIM_' + r[0]] = [[hdr2[j], num(r[j])] for j in range(1, 27) if hdr2[j]]
out['rev'] = rev
out['Q'] = Q
# ---- PSB comparison history
cmpf = A + 'Banks Model/PSB Model/PSB Comparison FY20-FY28.xlsx'
hist = {}
for tab in ['SBI', 'Canara', 'BOB', 'PNB', 'UBI', 'IndianBank', 'BankOfMaharashtra', 'BoI', 'CentralBankOfIndia']:
    R = rows(cmpf, tab)
    hist[tab] = {str(r[0]).strip(): [num(x) for x in r[1:9]] for r in R[3:21] if r and r[0]}
out['hist'] = hist
# ---- PSU working
wf = A + 'Misc Research Work/Sector Studies/PSB NIM and Treasury Analysis/PSB NIM and Treasury Analysis Q2FY27.xlsx'
out['w'] = {ws: rows(wf, ws) for ws in ['Model_Data', 'Inputs', 'NIM_Trend', 'NIM_Sensitivity', 'Treasury_Income', 'Bond_MTM', 'Scorecard', 'Summary', 'Notes']}
json.dump(out, open(S + '/gather.json', 'w'), default=str)
# ---- print what the narrative needs
for r in hh:
    if r[0] in ('2018-01', '2019-03', '2022-04', '2023-03', '2025-01', '2025-10', '2026-09', '2026-10', '2026-11'):
        print('rates', r[:24])
for k, v in blk.items():
    print(k, v[0], v[-1])
print('bench', out['bench'][0], out['bench'][-1])
print('sys', out['sys_hdr'], out['sys'][-1], out['sys'][-13])
for t, d in rev.items():
    if t.startswith('NIM_'):
        print(t, d[-9:])
        continue
    print(t, {n[:8]: (v[-4:] if '|' not in n else v) for n, v in d.items() if t in ('NIM', 'PCR 2', 'CET 1', 'CAR') or '|' in n})
for t in ['CASA', 'Deposits', 'Advances', 'Slippages']:
    print(t, 'sum', [round(sum(v[i] or 0 for n, v in rev[t].items() if '|' not in n)) for i in range(8)])
agg = {}
for lab in ['NII', 'Non-Interest Income', 'PPoP', 'PPoP Ex Treasury', 'Provisions', 'PAT']:
    ks = {k: next((x for x in hist[k] if x == lab or x.startswith(lab[:10]) and ('Ex' in x) == ('Ex' in lab) and 'YoY' not in x), None) for k in hist}
    agg[lab] = [round(sum(hist[k][ks[k]][i] or 0 for k in hist)) for i in range(8)]
    print('agg', lab, agg[lab])
print(sorted(hist['SBI']))
