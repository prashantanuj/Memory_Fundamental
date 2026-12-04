"""Spec + extraction of actuals (Rs mn) and model FY27E for the Q3FY27 preview."""
import json, glob, os, statistics, openpyxl
S = os.path.dirname(os.path.abspath(__file__))

# banks: name, group, file prefix, sheet, (cols Q3FY26,Q1FY27,Q2FY27), unit->Rs mn, rows nii,total,ppop,prov,pat,loans,deposits
PSB, PVT, SFB = 'Public Sector Banks', 'Private Sector Banks', 'Small Finance Banks'
B = [
 ('State Bank of India', PSB, 'B__SBI', 'Qtrly-new', (79,81,82), 1000, 11,30,41,46,52,88,84),
 ('Bank of Baroda', PSB, 'B__BOB', 'Quarterly', (103,105,106), 1, 9,16,21,22,30,131,134),
 ('Punjab National Bank', PSB, 'B__PNB', 'Quarterly', (93,95,96), 1, 12,20,24,25,36,140,142),
 ('Canara Bank', PSB, 'B__Canara', 'Quarterly', (88,90,91), 1, 9,18,22,23,32,120,123),
 ('Union Bank of India', PSB, 'B__UBI', 'Quarterly', (100,102,103), 1, 9,16,20,21,29,79,100),
 ('Bank of India', PSB, 'B__BoI', 'Quarterly', (87,89,90), 1, 9,16,20,21,30,103,106),
 ('Indian Bank', PSB, 'B__Indian', 'Qtrly', (16,18,19), 1, 15,27,34,36,46,65,56),
 ('Central Bank of India', PSB, 'B__Central', 'Quarterly', (16,18,19), 1, 14,21,28,30,40,59,50),
 ('Bank of Maharashtra', PSB, 'B__Bank_of_Maharashtra', 'Qtrly', (4,6,7), 1, 14,26,33,35,45,64,55),
 ('HDFC Bank', PVT, 'B__HDFC', 'Qtly', (95,97,98), 1, 10,32,39,44,52,78,63),
 ('ICICI Bank', PVT, 'B__ICICI', 'Qtrly', (219,227,231), 10, 14,26,33,35,46,65,57),
 ('Axis Bank', PVT, 'B__Axis', 'Qtrly', (237,245,249), 1, 12,18,26,28,44,62,54),
 ('Kotak Mahindra Bank', PVT, 'B__Kotak', 'Qtrly', (64,72,76), 10, 14,26,32,34,47,62,54),
 ('IndusInd Bank', PVT, 'B__IndusInd', 'Qtrly', (31,33,34), 1, 14,53,59,61,71,152,144),
 ('Yes Bank', PVT, 'B__Yes', 'Qtrly', (282,290,294), 1, 14,31,37,39,43,57,52),
 ('Federal Bank', PVT, 'B__Federal', 'Quarterly', (278,286,290), 10, 14,58,64,66,74,93,85),
 ('RBL Bank', PVT, 'B__RBL', 'Qtrly', (35,37,38), 1, 14,44,50,52,63,137,129),
 ('Bandhan Bank', PVT, 'B__Bandhan', 'Qtrly', (16,18,19), 1, 14,26,33,35,45,62,54),
 ('Karur Vysya Bank', PVT, 'B__Karur', 'Qtrly', (44,46,47), 1, 14,27,34,36,46,68,60),
 ('City Union Bank', PVT, 'B__City', 'Qtrly', (35,37,38), 1, 14,26,32,34,44,73,65),
 ('South Indian Bank', PVT, 'B__south', 'Qtrly', (44,46,47), 1, 14,25,32,34,45,67,58),
 ('Karnataka Bank', PVT, 'B__Karnataka', 'Qtrly', (44,46,47), 1, 14,27,33,35,44,65,57),
 ('Tamilnad Mercantile Bank', PVT, 'B__Tamilnad', 'Qtrly', (20,22,23), 1, 15,21,29,31,40,57,49),
 ('DCB Bank', PVT, 'B__DCB', 'Qtrly', (20,22,23), 1, 14,27,35,38,48,67,58),
 ('Equitas Small Finance Bank', SFB, 'B__Equitas', 'Qtrly', (20,22,23), 1, 15,23,31,33,44,61,53),
 ('Ujjivan Small Finance Bank', SFB, 'B__Ujjivan', 'Qtrly', (15,17,18), 1, 14,29,35,37,46,63,55),
 ('Jana Small Finance Bank', SFB, 'B__Jana', 'Qtrly', (20,22,23), 1, 15,25,33,35,44,61,53),
 ('Utkarsh Small Finance Bank', SFB, 'B__Utkarsh', 'Qtrly', (23,25,26), 1, 15,29,35,37,46,63,55),
]
# NBFCs: unit 10 (Rs cr -> Rs mn). Row specs may be int or expression "a+b"/"a-b" of rows.
DIV, GOLD, HFC, MSME, VEH, MFI, CARD = ('Diversified NBFCs','Gold Finance','Housing Finance','MSME Finance',
                                       'Vehicle Finance','Microfinance','Credit Cards')
STD = (3,5,6)
def N(name, grp, pref, nii, total, ppop, prov, pat, loans, cols=STD, basis='AUM'):
    return (name, grp, pref, 'Quarterly', cols, 10, nii, total, ppop, prov, pat, loans, None, basis)
NB = [
 N('Bajaj Finance', DIV,'N__Bajaj_Finance', 8,10,12,13,20,104),
 N('Tata Capital', DIV,'N__Tata', 6,9,13,14,18,51),
 N('Cholamandalam Inv & Fin', DIV,'N__Cholam', 8,8,10,11,14,50),
 N('L&T Finance', DIV,'N__L_T', 8,10,12,15,20,49),
 N('Aditya Birla Capital', DIV,'N__Aditya', 8,12,19,20,24,137),
 N('HDB Financial Services', DIV,'N__HDB', 21,33,46,50,68,142, basis='Gross loans'),
 N('Piramal Finance', DIV,'N__Piramal', 8,13,15,16,22,144, basis='Gross AUM'),
 N('IIFL Finance', DIV,'N__IIFL', 8,16,23,24,30,103),
 N('Poonawalla Fincorp', DIV,'N__Poonawalla', 33,35,37,38,25,97),
 N('Capri Global Capital', DIV,'N__Capri', 8,14,18,21,24,71),
 N('Jio Financial Services', DIV,'N__Jio', 42,'10-13',17,19,26,'JCL-Quarterly:40', basis='JCL AUM'),
 N('Northern Arc Capital', DIV,'N__Northern', 8,10,14,15,19,62, cols=(8,10,11)),
 N('Muthoot Finance', GOLD,'N__Muthoot', 10,'21+15',21,16,18,84),
 N('Manappuram Finance', GOLD,'N__Manappuram', 8,10,14,15,18,60),
 N('Bajaj Housing Finance', HFC,'N__Bajaj_Housing', 8,13,15,16,20,44),
 N('LIC Housing Finance', HFC,'N__LIC', 11,15,21,22,27,39, cols=(52,54,55), basis='Loans'),
 N('PNB Housing Finance', HFC,'N__PNB_Housing', 8,15,21,22,26,101),
 N('Can Fin Homes', HFC,'N__CanFin', 11,14,22,23,27,34, cols=(35,37,38), basis='Loans'),
 N('Aadhar Housing Fin', HFC,'N__Aadhar', 10,14,16,17,22,45),
 N('Aavas Financiers', HFC,'N__Aavas', 10,15,17,18,21,46),
 N('Home First Finance', HFC,'N__Home_First', 35,37,39,17,26,104),
 N('Aptus Value Housing', HFC,'N__Aptus', 13,12,15,16,19,42),
 N('India Shelter Finance', HFC,'N__India', 11,12,14,15,18,39),
 N('Sammaan Capital', HFC,'N__Sammaan', 11,16,24,25,30,123, cols=(16,18,19)),
 N('Repco Home Finance', HFC,'N__Repco', 11,14,21,22,26,60, cols=(27,29,30), basis='Loans'),
 N('Five-Star Business Fin', MSME,'N__Five', 11,11,13,14,16,62),
 N('Shriram Finance', VEH,'N__Shriram', 8,'8+15',16,17,20,51),
 N('M & M Financial Services', VEH,'N__Mahindra', 8,10,15,18,25,58),
 N('Sundaram Finance', VEH,'N__Sundaram', 18,'25+24',25,26,33,55),
 N('CreditAccess Grameen', MFI,'N__CreditAccess', 11,13,18,19,22,59),
 N('Satin Creditcare', MFI,'N__Satin', 32,33,35,16,25,42),
 N('SBI Card', CARD,'N__SBI_Card', '6-14',15,21,22,24,58, basis='Receivables'),
]
METRICS = ['nii','total','ppop','prov','pat','loans','dep']
QS = ['Q3FY26','Q1FY27','Q2FY27']

def _load(pref):
    p = glob.glob(os.path.join(S, 'q', pref + '*.json'))
    assert len(p) == 1, (pref, p)
    return json.load(open(p[0], encoding='utf-8'))

def _lic():
    # the NBFCs Model copy has no Q2FY27 column; the Result Update copy does
    p = 'D:/AI Work/Result Update/Q2FY27 Result Update/NBFCs/LIC HSG/LIC HSG- 2016 New .xlsx'
    ws = openpyxl.load_workbook(p, data_only=True)['Quarterly']
    rows = [[c.value for c in r] for r in ws.iter_rows()]
    return {'path': p, 'data': {'Quarterly': rows}}

def _val(data, sheet, spec, col):
    if spec is None: return None
    if isinstance(spec, str) and ':' in spec:
        sheet, spec = spec.split(':'); spec = int(spec)
    rows = data['data'][sheet]
    def one(r):
        v = rows[r-1][col] if col < len(rows[r-1]) else None
        return v if isinstance(v, (int, float)) and v > -2e9 else None
    if isinstance(spec, int): return one(spec)
    for op in '+-':
        if op in spec:
            a, b = (one(int(x)) for x in spec.split(op))
            if a is None or b is None: return None
            return a + b if op == '+' else a - b

def _lab(data, sheet, spec):
    if spec is None or (isinstance(spec, str) and ':' in spec): return ''
    r = int(str(spec).split('+')[0].split('-')[0])
    return ' '.join(str(x) for x in data['data'][sheet][r-1][:2] if isinstance(x, str)).strip()

def extract():
    out = []
    for kind, spec in (('Bank', B), ('NBFC', NB)):
        for t in spec:
            if kind == 'Bank':
                name, grp, pref, sheet, cols, unit = t[:6]; rows = t[6:13]; basis = 'Net advances'
            else:
                name, grp, pref, sheet, cols, unit = t[:6]; rows = t[6:13]; basis = t[13]
            d = _lic() if pref == 'N__LIC' else _load(pref)
            rec = dict(name=name, group=grp, kind=kind, basis=basis, path=d['path'],
                       sheet=sheet, rows=rows, labels=[_lab(d, sheet, r) for r in rows])
            for m, r in zip(METRICS, rows):
                for q, c in zip(QS, cols):
                    v = _val(d, sheet, r, c)
                    rec[(m, q)] = None if v is None else v * unit
            out.append(rec)
    return out

def model_estimates():
    wb = openpyxl.load_workbook('D:/AI Work/Valuation Update/Banks and NBFC Valuation Estimates.xlsx', data_only=True)
    res = {}
    for tab, n in (('Banks', 5), ('NBFCs', 6)):
        ws = wb[tab]
        hdr = {str(ws.cell(3, c).value): c for c in range(1, ws.max_column+1) if ws.cell(3, c).value}
        def col(prefix): return [v for k, v in hdr.items() if k.startswith(prefix)][0]
        blocks = {'nii':'Net Interest Income','ppop':'Pre-Provision','pat':'Adj Profit','adv':'Net Advances',
                  'abv':'Adj BVPS','roa':'ROA','roe':'ROE'}
        for r in range(6, ws.max_row+1):
            nm = ws.cell(r, 2).value
            if not nm or not ws.cell(r, 1).value or not isinstance(ws.cell(r,1).value, int): continue
            e = {'cmp': ws.cell(r, 3).value, 'tp': ws.cell(r, col('Target Price')).value}
            for k, p in blocks.items():
                c = col(p)
                for off, y in ((2,'FY26'), (3,'FY27'), (4,'FY28')):
                    v = ws.cell(r, c+off).value
                    e[k+y] = v if isinstance(v, (int, float)) else None
            res[nm.strip()] = e
    return res

if __name__ == '__main__':
    est = model_estimates()
    for x in extract():
        miss = [f'{m}:{q}' for m in METRICS for q in QS if x[(m,q)] is None and not (m=='dep' and x['kind']=='NBFC')]
        vals = ' '.join(f"{m}={x[(m,'Q3FY26')] or 0:,.0f}/{x[(m,'Q2FY27')] or 0:,.0f}" for m in METRICS[:6])
        p, v, pt = x[('ppop','Q2FY27')], x[('prov','Q2FY27')], x[('pat','Q2FY27')]
        tr = 1 - pt/(p-v) if p is not None and v is not None and p != v else None
        print(x['name'], vals, f"tax={tr:.2f}" if tr is not None else '', 'MISS '+','.join(miss) if miss else '', '' if x['name'] in est else 'NOEST')
        print('     ', x['labels'][:6])
