import openpyxl, json, os, re
from openpyxl.utils import column_index_from_string as ci
S = os.path.dirname(os.path.abspath(__file__))
A = 'D:/AI Work/'
PS = A + 'Misc Research Work/Sector Studies/PSB NIM and Treasury Analysis/'
out = {k: v for k, v in json.load(open(PS + 'Thematic Report/Working/gather.json')).items() if k in ('rates', 'blk', 'bench', 'mclr_rows', 'sys', 'sys_hdr')}
def rows(f, tab, **kw):
    return [list(r) for r in openpyxl.load_workbook(f, data_only=True, read_only=True)[tab].iter_rows(values_only=True, **kw)]
num = lambda v: float(v) if isinstance(v, (int, float)) else None
Q = ['Q3FY25', 'Q4FY25', 'Q1FY26', 'Q2FY26', 'Q3FY26', 'Q4FY26', 'Q1FY27', 'Q2FY27']
RV = {'ICICI': 'ICICI Bank', 'HDFC': 'HDFC Bank', 'Axis': 'Axis Bank', 'Kotak': 'Kotak', 'Federal': 'Federal', 'KVB': 'Karur', 'CUB': 'City Union', 'SIB': 'South Indian', 'TMB': 'Tamilnad',
      'DCB': 'DCB', 'Karnataka': 'Karnataka', 'RBL': 'RBL', 'Bandhan': 'Bandhan', 'AU': 'AU Small', 'IDFC': 'IDFC'}
rv = A + 'Result Review/Review sheet - All Banks.xlsx'
rev = {}
for tab in ['NIM', 'CASA', 'Deposits', 'Advances', 'CET 1', 'CAR']:
    R = rows(rv, tab)
    hdr = next(r for r in R[:8] if r and 'Q2FY27' in r)
    cols = [hdr.index(q) for q in Q]
    start = next(i for i, r in enumerate(R) if r and r[0] == 'Private')
    d = {}
    for k, n in RV.items():
        r = next(r for r in R[start:] if r and isinstance(r[0], str) and r[0].strip().startswith(n))
        d[k] = [num(r[c]) for c in cols]
    rev[tab] = d
    if tab == 'NIM':
        h2 = next(r for r in R[34:40] if 'Q2FY27' in r)
        for r in R[34:42]:
            if r and r[0] in ('Public', 'Private'):
                rev['NIM_' + r[0]] = [[h2[j], num(r[j])] for j in range(1, 27) if h2[j]]
# IndusInd and Yes are not in the review sheet: read their model quarterly tabs
def model_q(f, cols, lines):
    R = rows(A + 'Banks Model/Private Banks Model/' + f, 'Qtrly', max_row=200, max_col=300)
    return {k: [num(R[i - 1][c]) for c in cols] for k, i in lines.items()}
ind = model_q('IndusInd  Bank - Model.xlsm', range(27, 35), {'Deposits': 144, 'Advances': 152, 'CASA': 195})
k_ = ci('KI') - 1
yes = model_q('Yes Bank -  2016.xlsm', [k_ - 4 * n for n in range(7, -1, -1)], {'Deposits': 52, 'Advances': 57, 'CASA': 169})
for t in ('Deposits', 'Advances', 'CASA'):
    rev[t]['IndusInd'], rev[t]['Yes'] = ind[t], yes[t]
# Q2FY27 capital of the two, from their result notes
rev['CAR']['IndusInd'], rev['CET 1']['IndusInd'] = [None] * 7 + [16.59], [None] * 7 + [15.55]
rev['CAR']['Yes'], rev['CET 1']['Yes'] = [None] * 7 + [14.5], [None] * 7 + [13.7]
out['rev'], out['Q'] = rev, Q
wf = A + 'Misc Research Work/Sector Studies/Private Bank NIM and Treasury Analysis/Private Bank NIM and Treasury Analysis Q2FY27.xlsx'
out['w'] = {ws: rows(wf, ws) for ws in ['Model_Data', 'Inputs', 'NIM_Trend', 'NIM_Sensitivity', 'Treasury_Income', 'Bond_MTM', 'Scorecard', 'Summary', 'Notes']}
pw = PS + 'PSB NIM and Treasury Analysis Q2FY27.xlsx'
out['psu'] = {ws: rows(pw, ws) for ws in ['Model_Data', 'Inputs', 'NIM_Sensitivity', 'Treasury_Income', 'Bond_MTM']}
json.dump(out, open(S + '/gather.json', 'w'), default=str)
for t in ('Deposits', 'Advances', 'CASA'):
    s = [sum(v[i] or 0 for v in rev[t].values()) for i in range(8)]
    print(t, [round(x / 1e6, 2) for x in s], [k for k, v in rev[t].items() if None in v], 'yes', rev[t]['Yes'][-3:], 'ind', rev[t]['IndusInd'][-3:])
for t in ('CAR', 'CET 1', 'NIM'):
    print(t, {k: v[-1] for k, v in rev[t].items()})
print(rev['NIM_Private'][-12:]); print(rev['NIM_Public'][-8:])
d = json.load(open(S + '/ratios.json'))
def prow(k, p):
    for key, v in d[k]['data'].items():
        if re.sub(r'\s+', ' ', key.split('::', 1)[1]).lower().startswith(p.lower()):
            return v
    return [None] * 8
for lab in ['Net interest income', 'Pre- provisioning', 'Provision & Contingency', 'PAT', 'Advances', 'Deposits']:
    print(lab, [round(sum(prow(k, lab)[i] or 0 for k in d) / 1000) for i in range(8)], [k for k in d if None in prow(k, lab)])
for lab in ['GNPA', 'NNPA', 'PCR', 'ROAA', 'ROAE', 'RoE', 'CASA ratio', 'Cost of deposit', 'Net int margin', 'CAR (%)', 'Credit Costs', 'Cost to income']:
    print(lab, {k: (prow(k, lab)[5], prow(k, lab)[7]) for k in d})
