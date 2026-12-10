import openpyxl, json, re
D = 'D:/AI Work/Banks Model/PSB Model/'
# key: (file, tab, divisor to get Rs bn)
B = {'SBI': ('SBI Standalone -2016new.xlsx', 'Ratios', 1), 'BOB': ('BOB - 2016.xlsx', 'Ratios', 1000), 'PNB': ('PNB - 2016.xlsx', 'new ratios', 1000),
     'Canara': ('Canara - 2016.xlsx', 'new ratios', 1000), 'Union': ('UBI - Model.xlsx', 'new ratios', 1000), 'BOI': ('BoI - 2016.xlsx', 'New ratios', 1000),
     'Indian': ('Indian Bank Model.xlsm', 'Ratios', 1000), 'BOM': ('Bank of Maharashtra Model.xlsm', 'Ratios', 1000), 'Central': ('Central Bank of India Model.xlsm', 'Ratios', 1000)}
out = {}
for k, (f, tab, div) in B.items():
    wb = openpyxl.load_workbook(D + f, data_only=True, read_only=True)
    rows = list(wb[tab].iter_rows(max_row=145, max_col=40, values_only=True))
    hdr = None
    for r in rows[:15]:
        m = {}
        for j, v in enumerate(r):
            s = str(v).strip() if v is not None else ''
            g = re.fullmatch(r'(?:FY)?\s*(?:20)?(2[4-8])\s*[EA]?(?:\.0)?', s) if s else None
            if g and (len(s) > 3):
                m[2000 + int(g.group(1))] = j
        if len(m) == 5:
            hdr = m; break
    assert hdr, (k, rows[3])
    sec, data = '', {}
    labcol = None
    for r in rows:
        lab = next((str(v).strip() for v in r[:3] if isinstance(v, str) and v.strip() and not v.startswith('#')), '')
        if not lab:
            continue
        if re.match(r'(?i)(profit & loss|balance sheet$|balance sheet \(|growth matrix|asset quality|yields|other operating|capital adequacy ratios|valuation table|du ?pont)', re.sub(r'\s+', ' ', lab)):
            sec = lab
            continue
        vals = [r[hdr[y]] if isinstance(r[hdr[y]], (int, float)) else None for y in range(2024, 2029)]
        if all(v is None for v in vals):
            continue
        data.setdefault(f'{sec}::{lab}', vals)
    out[k] = {'div': div, 'data': data}
    print(k, hdr, len(data), sorted(set(x.split('::')[0] for x in data))[:14])
json.dump(out, open(__file__.replace('psb_ratios.py', 'psb.json'), 'w'), indent=0)
