import openpyxl, xlrd, json, re, os
S = os.path.dirname(os.path.abspath(__file__))
D = 'D:/AI Work/Banks Model/Private Banks Model/'
F = {'ICICI': 'ICICI Bank - Model.xls', 'HDFC': 'HDFC Bank -Model- 2016.xlsx', 'Axis': 'Axis Bank - 2016.xlsx', 'Kotak': 'Kotak Bank - Model.xls', 'Federal': 'Federal Bank - Model.xlsx',
     'KVB': 'Karur Vysya  Bank - Model - 2016-new.xlsx', 'CUB': 'City Union  Bank - Model - 2016-new.xlsm', 'SIB': 'south indian Bank - Model - 2016-new.xlsx', 'TMB': 'Tamilnad  Mercantile Bank.xlsm',
     'DCB': 'DCB Bank Model.xlsm', 'Karnataka': 'Karnataka Bank - Model - new.xlsm', 'IndusInd': 'IndusInd  Bank - Model.xlsm', 'RBL': 'RBL - Model New.xlsx', 'Yes': 'Yes Bank -  2016.xlsm',
     'Bandhan': 'Bandhan Bank - Model.xlsm', 'AU': 'AU Small Finance Bank - Model.xlsx', 'IDFC': 'IDFC First Bank - Model.xlsx'}
SEC = r'(profit & loss|balance sheet$|balance sheet \(|growth matrix|asset quality|yields|other operating|capital adequacy ratios|valuation table|du ?pont|profitability ratios|operational ratios)'
out = {}
for k, f in F.items():
    if f.endswith('.xls'):
        wb = xlrd.open_workbook(D + f); names = wb.sheet_names()
        get = lambda n: [wb.sheet_by_name(n).row_values(i)[:40] for i in range(min(160, wb.sheet_by_name(n).nrows))]
    else:
        wb = openpyxl.load_workbook(D + f, data_only=True, read_only=True); names = wb.sheetnames
        get = lambda n: [list(r) for r in wb[n].iter_rows(max_row=160, max_col=40, values_only=True)]
    tab = 'Ratio' if k == 'Federal' else next((n for n in names if n.lower() == 'new ratios'), 'Ratios')
    rows = get(tab)
    hdr = None
    for r in rows[:15]:
        m = {}
        for j, v in enumerate(r):
            s = str(v).strip() if v is not None else ''
            g = re.fullmatch(r'(?:FY)?\s*(?:20)?(2[1-8])\s*[EA]?(?:\.0)?', s)
            if g and len(s) > 3:
                m[2000 + int(g.group(1))] = j
        if {2024, 2025, 2026, 2027, 2028} <= set(m):
            hdr = m; break
    assert hdr, (k, tab, rows[:6])
    sec, data, title = '', {}, ' '.join(str(v) for r in rows[:6] for v in r if isinstance(v, str))
    for r in rows:
        lab = next((str(v).strip() for v in r[:3] if isinstance(v, str) and v.strip() and not v.startswith('#')), '')
        if not lab:
            continue
        if re.match('(?i)' + SEC, re.sub(r'\s+', ' ', lab)):
            sec = lab; continue
        vals = [r[hdr[y]] if y in hdr and isinstance(r[hdr[y]], (int, float)) else None for y in range(2021, 2029)]
        if all(v is None for v in vals):
            continue
        data.setdefault(f'{sec}::{lab}', vals)
    unit = re.findall(r'(?i)(rs\.?\s*(?:mn|bn|million|billion|crore|cr)\b)', title)
    out[k] = {'tab': tab, 'unit': unit, 'data': data}
    nii = next((v for key, v in data.items() if key.split('::')[1].lower().startswith('net interest income')), [None] * 8)
    print(k, tab, unit, sorted(hdr)[0], len(data), 'NII', [None if x is None else round(x, 1) for x in nii])
json.dump(out, open(S + '/ratios.json', 'w'), indent=0)
