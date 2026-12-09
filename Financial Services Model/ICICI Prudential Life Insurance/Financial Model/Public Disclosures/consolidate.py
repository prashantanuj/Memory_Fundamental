import json, os

indir = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\Public Disclosures\parsed'
outdir = indir

SIGNATURES = {
    'RA': ['(a) Premium L-4', 'Surplus/(deficit) (D) =(A)-(B)-(C)'],
    'Premium': ['First year premiums', 'Renewal premiums', 'Single premiums'],
    'Commission': ['Gross Commission', 'Individual agents'],
    'Opex': ['Employees\u2019 remuneration and welfare benefits'],
    'Benefits': ['Benefits Paid (Gross)', '(a) Claims by death'],
    'PL': ["Profit / (Loss) after tax", 'Amounts transferred from the Policyholders Account (Technical Account)'],
}

def find_page(d, sig_keys):
    best = None
    best_score = 0
    for pagekey, rows in d.items():
        if not isinstance(rows, dict):
            continue
        score = sum(1 for sk in sig_keys if any(sk.lower() in rk.lower() for rk in rows.keys()))
        if score > best_score:
            best_score = score
            best = pagekey
    return best if best_score > 0 else None

out = {}
for fname in sorted(os.listdir(indir)):
    if not fname.endswith('.json'):
        continue
    fy = fname.replace('.json', '')
    d = json.load(open(os.path.join(indir, fname), encoding='utf-8'))
    year_out = {}
    for name, sigs in SIGNATURES.items():
        pk = find_page(d, sigs)
        if pk:
            year_out[name] = {'source_page_key': pk, 'rows': d[pk]}
        else:
            year_out[name] = None
    out[fy] = year_out
    print(fy, {k: (v['source_page_key'] if v else None) for k, v in year_out.items()})

with open(os.path.join(outdir, 'consolidated.json'), 'w', encoding='utf-8') as f:
    json.dump(out, f, indent=1, ensure_ascii=False)
print('wrote consolidated.json')
