import json, os, re, datetime as dt
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font as XF, PatternFill, Alignment
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

S = os.path.dirname(os.path.abspath(__file__))
OUT = 'D:/AI Work/Misc Research Work/Sector Studies/NBFC Rising Rate NIM Analysis/Thematic Report/'
CH = OUT + 'Charts/'
os.makedirs(CH, exist_ok=True)
NAME = 'NBFCs Rising Rate NIM_Thematic Report_Sunidhi12122026'
WBK = 'D:/AI Work/Misc Research Work/Sector Studies/NBFC Rising Rate NIM Analysis/NBFC Rising Rate NIM Analysis Q2FY27.xlsx'
PAGES = json.load(open(S + '/pages.json')) if os.path.exists(S + '/pages.json') else {}

RED, TAN, ORG, DARK, GREY, BROWN = '#E8736B', '#CDB09C', '#F2A65A', '#8B1E1E', '#8C8C8C', '#7A5C4A'
PAL = [RED, TAN, ORG, GREY, BROWN, DARK]
plt.rcParams.update({'font.family': 'Calibri', 'font.size': 8, 'axes.spines.top': False, 'axes.spines.right': False,
                     'axes.spines.left': False, 'axes.grid': True, 'axes.grid.axis': 'y', 'grid.color': '#E5E5E5', 'axes.axisbelow': True})
exec(open(S + '/helpers.py', encoding='utf-8').read())

# =============================================================== data from the analysis workbook
wbk = openpyxl.load_workbook(WBK, data_only=True)
def rows_of(sheet, r0=5, r1=35, c1=45):
    ws = wbk[sheet]
    return [[ws.cell(r, c).value for c in range(1, c1)] for r in range(r0, r1 + 1)]

INP, MDt, HIS, VAL, SCO, LAD = (rows_of(s) for s in ('Inputs', 'Model_Data', 'History', 'Valuation', 'Scorecard', 'Rate_Ladder'))
N = len(INP)
NB = [r[0] for r in INP]
assert N == 31 and NB == [r[0] for r in MDt]
POS = {('Upside', 'FY27E'): 6, ('Upside', 'FY28E'): 42, ('Base', 'FY27E'): 78, ('Base', 'FY28E'): 114, ('Stress', 'FY27E'): 150, ('Stress', 'FY28E'): 186}
SEN = {k: rows_of('Sensitivity', p, p + N, 10) for k, p in POS.items()}      # N company rows + total row
SUM = [[wbk['Summary'].cell(r, c).value for c in range(1, 9)] for r in (5, 6, 7)]
WS_GRID = wbk['Grid']
GR = {k: [[WS_GRID.cell(r0 + 1 + i, c).value for c in range(1, 6)] for i in range(6)] for k, r0 in (('A', 4), ('B', 13), ('C', 22))}
SEG = [[wbk['Segments'].cell(r, c).value for c in range(1, 13)] for r in range(5, 12)]
D6 = json.load(open(S + '/data6.json'))
VJ = json.load(open(S + '/val.json'))
RT = json.load(open(S + '/rates.json'))['rates']
rate = {r[0]: r for r in RT}
bn = lambda cr: cr / 100
SHORT = {'Aditya Birla Capital': 'ABCL', 'Mahindra & Mahindra Financial': 'M&M Fin', 'Cholamandalam Investment': 'Chola', 'LIC Housing Finance': 'LIC HF', 'Bajaj Housing Finance': 'Bajaj Housing',
         'PNB Housing Finance': 'PNB HF', 'Aadhar Housing Finance': 'Aadhar', 'Aptus Value Housing': 'Aptus', 'India Shelter Finance': 'India Shelter', 'Home First Finance': 'Home First',
         'Repco Home Finance': 'Repco', 'Canfin Homes': 'Canfin', 'Aavas Financiers': 'Aavas', 'Five-Star Business Finance': 'Five-Star', 'CreditAccess Grameen': 'CreditAccess',
         'Satin Creditcare': 'Satin', 'Capri Global Capital': 'Capri', 'Poonawalla Fincorp': 'Poonawalla', 'Northern Arc Capital': 'Northern Arc', 'HDB Financial Services': 'HDB Fin',
         'Sammaan Capital': 'Sammaan', 'Piramal Finance': 'Piramal', 'Shriram Finance': 'Shriram', 'Sundaram Finance': 'Sundaram', 'Tata Capital': 'Tata Capital', 'IIFL Finance': 'IIFL',
         'Muthoot Finance': 'Muthoot', 'Manappuram Finance': 'Manappuram', 'SBI Cards': 'SBI Cards', 'Bajaj Finance': 'Bajaj Fin', 'L&T Finance': 'L&T Fin'}
SH = [SHORT[n] for n in NB]
ix = {n: i for i, n in enumerate(NB)}
GROUPS = ['Housing finance', 'Diversified', 'Vehicle finance', 'Gold finance', 'Credit cards', 'Microfinance', 'MSME finance']
GRP = [r[11] for r in INP]
ASSUMED = [str(r[9]).startswith('Assumed') for r in INP]
star = lambda i: NB[i] + (' *' if ASSUMED[i] else '')
FYL = ['FY23', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E']

def sec_sum(key, yi):
    return sum(D6[n][key][yi] for n in NB if D6[n][key][yi] is not None)

NII_H = [sec_sum('nii', y) / 100 for y in range(1, 6)]
PBT_H = [sec_sum('pbt', y) / 100 for y in range(1, 6)]
PAT_H = [sec_sum('pat', y) / 100 for y in range(1, 6)]
ADV_H = [sec_sum('adv', y) / 100 for y in range(1, 6)]
BOR_H = [sec_sum('borr', y) / 100 for y in range(1, 6)]
b27, b28, x27, x28, u27, u28 = (SEN[k][N] for k in (('Base', 'FY27E'), ('Base', 'FY28E'), ('Stress', 'FY27E'), ('Stress', 'FY28E'), ('Upside', 'FY27E'), ('Upside', 'FY28E')))
pbt28 = MDt and sum(r[9] for r in MDt)
pbt27 = sum(r[8] for r in MDt)
pat28 = sum(r[12] for r in MDt)
TOTL = [r for r in LAD]
sum_assets = sum(r[2] for r in LAD); sum_borr = sum(r[3] for r in LAD)
ast_rep = sum(r[4] for r in LAD); liab_rep = sum(r[5] for r in LAD); gap_tot = sum(r[6] for r in LAD)
w_fa = sum(MDt[i][2] * INP[i][5] for i in range(N)) / sum(r[2] for r in MDt)
w_fb = sum(MDt[i][5] * (INP[i][2] + INP[i][3]) for i in range(N)) / sum(r[5] for r in MDt)
Wf, Xf, Yf = (sum(r[c] for r in MDt) for c in (19, 20, 21))
pt_be = Yf / (Wf + 0.9 * Xf)                       # break-even pass-through to loans, base hikes
adv_g = (ADV_H[4] / ADV_H[2]) ** 0.5 - 1
vf = lambda i, k, y: VJ[NB[i]][k][y]
pct = lambda v, d=1: 'n.a.' if v is None else f'{v * 100:.{d}f}'
f0 = lambda v: 'n.a.' if v is None else (f'({abs(v):,.0f})' if v < -0.5 else f'{abs(v):,.0f}')
f1 = lambda v: 'n.a.' if v is None else f'{v:,.1f}'
f2 = lambda v: 'n.a.' if v is None else f'{v:,.2f}'
sg = lambda v, d=1: 'n.a.' if v is None else ('0.0' if abs(v) < 0.5 * 10 ** -d else f'{v:+.{d}f}')
sp = lambda v, d=1: 'n.a.' if v is None else sg(v * 100, d)
grpmean = lambda g, f: sum(f(i) for i in range(N) if GRP[i] == g) / sum(1 for i in range(N) if GRP[i] == g)
print('base', b27[4], b28[4], 'pbt%', b28[6], 'stress', x28[4], x28[6], 'upside', u28[4], u28[6], 'breakeven pt', pt_be, 'wfa', w_fa, 'wfb', w_fb, 'gap', gap_tot / sum_assets)

LATEST = '2026-10'
mlab = lambda s: dt.date(int(s[:4]), int(s[5:7]), 1).strftime('%b-%y')
RANK = sorted(range(N), key=lambda i: -SEN[('Base', 'FY28E')][i][6])
RK = {i: k + 1 for k, i in enumerate(RANK)}
ret = lambda i, y: VJ[NB[i]]['roe'][y]

# aggregate yield, cost, spread by group from History
def hist_val(i, kind, y):                       # kind 0 yield, 1 cof, 2 spread ; y index 1..5 -> FY24..FY28
    return HIS[i][25 + kind * 5 + (y - 1)]
def wavg(idxs, kind, y):
    num = den = 0.0
    for i in idxs:
        v = hist_val(i, kind, y)
        base = D6[NB[i]]['adv' if kind == 0 else 'borr']
        w = ((base[y] or 0) + (base[y - 1] or 0)) / 2
        if isinstance(v, (int, float)) and w:
            num += v * w; den += w
    return num / den if den else None
ALL = list(range(N))
yl = [wavg(ALL, 0, y) for y in range(1, 6)]
cl = [wavg(ALL, 1, y) for y in range(1, 6)]
def cg(i, key):
    d = D6[NB[i]][key]
    return ((d[5] / d[3]) ** 0.5 - 1) * 100
SB27, SB28 = SEN[('Base', 'FY27E')], SEN[('Base', 'FY28E')]
SU28, SS28 = SEN[('Upside', 'FY28E')], SEN[('Stress', 'FY28E')]
# screen
def rank_of(vals, higher_better):
    idx = [i for i in range(N) if isinstance(vals[i], (int, float))]
    s = sorted(idx, key=lambda i: -vals[i] if higher_better else vals[i])
    r = {i: k + 1 for k, i in enumerate(s)}
    med = (len(idx) + 1) / 2
    return [r.get(i, med) for i in range(N)]
pabv = [VAL[i][27] if isinstance(VAL[i][27], (int, float)) and VAL[i][27] > 0 else None for i in range(N)]
roe28 = [vf(i, 'roe', 4) for i in range(N)]
gro = [cg(i, 'adv') for i in range(N)]
ratef = [SB28[i][6] for i in range(N)]
ccst = [vf(i, 'cc', 4) for i in range(N)]
R1_, R2_, R3_, R4_, R5_ = rank_of(pabv, False), rank_of(roe28, True), rank_of(gro, True), rank_of(ratef, True), rank_of(ccst, False)
score = [0.3 * R1_[i] + 0.3 * R2_[i] + 0.2 * R3_[i] + 0.1 * R4_[i] + 0.1 * R5_[i] for i in range(N)]
SRK = sorted(range(N), key=lambda i: score[i])
srk = {i: k + 1 for k, i in enumerate(SRK)}

# NBFC credit (RBI)
wc = openpyxl.load_workbook('D:/AI Work/Banking Industry Data/1 Master Workbooks/NBFC Credit by Sector.xlsx', data_only=True)
cs = wc['Summary']
RBI = []
for r in range(5, 20):
    lab = str(cs.cell(r, 1).value).strip()
    RBI.append([lab] + [cs.cell(r, c).value for c in (2, 3, 4, 5, 6, 7, 8, 9)])
bvn = wc['Banks vs NBFC']
BVN = [[bvn.cell(r, c).value for c in range(1, 7)] for r in range(4, 13)]
rbi = {r[0]: r for r in RBI}
NBFC_TOT = rbi['NBFC Credit']

# =============================================================== cover
cov = doc.add_table(rows=1, cols=2)
borders(cov, bottom='single')
cov.autofit = False
a, b = cov.rows[0].cells
a.width, b.width = Cm(8), Cm(CW - 8)
a.paragraphs[0].add_run().add_picture(S + '/logo.png', width=Cm(5.2))
rich(a.add_paragraph(), 'Institutional Research', 13, '8B1E1E', True)
p = b.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, 'NBFC Sector', 24, '8B1E1E', True)
p.paragraph_format.space_after = Pt(0)
p = b.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, 'NBFCs in a Rising Rate Cycle: housing lenders gain, fixed-rate lenders pay', 12, '8B1E1E', True)
p = b.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, 'Thematic Research Report  |  December 12, 2026', 9.5, bold=True)
fix(cov, [6.5, CW - 6.5])

body = doc.add_table(rows=1, cols=2)
borders(body)
body.autofit = False
side, main = body.rows[0].cells
side.width, main.width = Cm(1.1), Cm(CW - 1.1)
shade(side, 'D9D2C9')
tcpr = side._tc.get_or_add_tcPr()
td = OxmlElement('w:textDirection'); td.set(qn('w:val'), 'btLr'); tcpr.append(td)
va = OxmlElement('w:vAlign'); va.set(qn('w:val'), 'center'); tcpr.append(va)
p = side.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
rich(p, 'NBFC Sector Update', 16, bold=True)
main.paragraphs[0].paragraph_format.space_after = Pt(2)
rich(main.paragraphs[0], 'Executive Summary', 12, '8B1E1E', True)

def ex_head(t, text):
    para(f'**{t}**', size=9.5, after=0, keep=True, where=main)
    para(text, size=9.5, after=3, where=main)

hsg = next(r for r in SEG if r[0] == 'Housing finance'); vsg = next(r for r in SEG if r[0] == 'Vehicle finance')
n_gain = sum(1 for i in range(N) if SEN[('Base', 'FY28E')][i][6] > 0.005)
n_lose = sum(1 for i in range(N) if SEN[('Base', 'FY28E')][i][6] < -0.005)
ex_head('A rate-hike cycle with an uneven payoff', f'The repo rate has moved from 5.25% to 6.00% in two months. For 31 NBFCs the 4 December 50bp hike and a further 25bp that we assume in February add about ₹{bn(b28[4]):.0f}bn to FY28E net interest income (NII) over our estimates, {b28[6] * 100:.1f}% of profit before tax (PBT), and nothing in FY27E ({bn(b27[4]):+.0f}bn). The average hides the spread: {n_gain} NBFCs gain more than 0.5% of FY28E PBT and {n_lose} lose more than that.')
ex_head('Housing finance gains, fixed-rate lenders lose', f'Housing lenders have {hsg[3] * 100:.0f}% floating-rate loans against {hsg[4] * 100:.0f}% floating or short-term borrowings and gain {hsg[7] * 100:.1f}% of PBT. Vehicle lenders ({vsg[3] * 100:.0f}% floating loans) lose {abs(vsg[7]) * 100:.1f}%, SBI Cards {abs(SEN[("Base", "FY28E")][ix["SBI Cards"]][6]) * 100:.1f}%, and gold lenders about {abs(next(r for r in SEG if r[0] == "Gold finance")[7]) * 100:.0f}%.')
ex_head('The sector is close to break-even', f'About {ast_rep / sum_assets * 100:.0f}% of loans and {liab_rep / sum_borr * 100:.0f}% of borrowings reprice within 12 months. A 100bp rise would add ₹{bn(-gap_tot * 100 / 10000):.0f}bn a year. If loans pass on less than about {pt_be * 100:.0f}% of the rise, the sector loses.')
ex_head('Stress and upside', f'With 85% pass-through on floating loans, 70% on new fixed-rate loans and a 25bp rise in credit spreads, FY28E NII is ₹{abs(bn(x28[4])):.0f}bn lower ({x28[6] * 100:.1f}% of PBT). With full pass-through and 50bp more in February the gain is ₹{bn(u28[4]):.0f}bn.')
ex_head('Margins and earnings', f'In FY26 the weighted yield on advances of the group moved {(yl[2] - yl[1]) * 1e4:+.0f}bp and its cost of borrowings {(cl[2] - cl[1]) * 1e4:+.0f}bp. We estimate PAT of the 31 NBFCs at ₹{PAT_H[3] / 1000:.2f}tn in FY27E and ₹{PAT_H[4] / 1000:.2f}tn in FY28E (₹{PAT_H[2] / 1000:.2f}tn in FY26), led by loan growth of about {adv_g * 100:.0f}% a year and lower credit cost.')
ex_head('Our view', 'We rate only LIC Housing Finance (BUY, target ₹735). The other 30 NBFCs are not rated (NR). On our screen, which blends valuation, return on equity, growth, credit cost and rate benefit, ' + ', '.join(NB[i] for i in SRK[:3]) + ' rank highest; the screen is not a rating.')
para('**Key estimates: 31 NBFCs (aggregate of in-house models)**', size=9, after=1, keep=True, where=main)
rows = [['₹ bn', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E'],
        ['Net interest income'] + [f'{v:,.0f}' for v in NII_H],
        ['Profit before tax'] + [f'{v:,.0f}' for v in PBT_H],
        ['Net profit'] + [f'{v:,.0f}' for v in PAT_H],
        ['Advances'] + [f'{v:,.0f}' for v in ADV_H],
        ['Borrowings'] + [f'{v:,.0f}' for v in BOR_H]]
k = main.add_table(rows=len(rows), cols=6)
borders(k, top='single', bottom='single', insideH='single')
for i, r in enumerate(rows):
    for j, v in enumerate(r):
        c = k.cell(i, j)
        c.paragraphs[0].paragraph_format.space_after = Pt(0)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT if j else WD_ALIGN_PARAGRAPH.LEFT
        rich(c.paragraphs[0], v, 8.5, bold=i == 0 or r[0] == 'Net profit')
        if i == 0:
            shade(c, 'D9D2C9')
fix(k, [6.2] + [2.0] * 5)
p = main.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, '**Prashant Kumar**\nprashantkumar@sunidhi.com\nPhone: +91-022-6677 1669', 9)
fix(body, [1.1, CW - 1.1])

# =============================================================== contents + snapshot
newpage()
para('Contents', size=14, color='8B1E1E', bold=True, justify=False)
TOC = ['The investment theme', 'The rate cycle and how it reaches NBFCs', 'Funding and loan mix', 'Net interest margin: where NBFCs stand', 'What the rate hikes do to margins',
       'Earnings, asset quality and capital', 'Valuation and view', 'Workings and assumptions', 'Company-wise financial summary', 'Disclosures and disclaimer']
table([['Section', 'Page']] + [[t, str(PAGES.get(t, ''))] for t in TOC], [15.2, 3.0], size=10, band=False)
para('')
rows = [['NBFC', 'CMP (₹)', 'Rating', 'Target (₹)', 'PAT FY26 (₹bn)', 'PAT FY27E (₹bn)', 'PAT FY28E (₹bn)', 'RoA FY27E (%)', 'RoE FY27E (%)', 'P/ABV FY27E (x)', 'P/ABV FY28E (x)']]
order = sorted(range(N), key=lambda i: (GROUPS.index(GRP[i]), NB[i]))
for i in order:
    m = MDt[i]; v = VAL[i]
    rows.append([star(i), f0(v[1]), 'BUY' if NB[i] == 'LIC Housing Finance' else 'NR', '735' if NB[i] == 'LIC Housing Finance' else '-', f0(bn(m[10])), f0(bn(m[11])), f0(bn(m[12])),
                 pct(v[15 - 0]) if False else pct(vf(i, 'roa', 3), 2), pct(vf(i, 'roe', 3)), f2(v[26]) if isinstance(v[26], (int, float)) else 'n.a.', f2(v[27]) if isinstance(v[27], (int, float)) else 'n.a.'])
table_ex('NBFC snapshot', 'Company, Sunidhi Research. Prices of 11 December 2026. * borrowing and loan mix assumed by us. Rating and target are from our latest result update on the covered company; NR = not rated', rows,
         [4.4, 1.3, 1.3, 1.3, 1.4, 1.4, 1.4, 1.4, 1.4, 1.45, 1.45], size=7.5)

# =============================================================== 1 theme
chapter('The investment theme')
para('NBFCs borrow from banks and markets and lend on to households and small businesses. Because most of that funding reprices with the policy rate within a year, NBFCs are more exposed to a rate cycle than banks, which hold cheap, sticky deposits. In the 2025 easing cycle yields and funding costs of the group fell by about the same amount, but rates have now turned and the order of repricing matters. This report asks four questions.')
bullets(['**Which NBFCs gain and which lose** from the hikes of October and December 2026 and from a further hike?',
         '**How much of the gain survives** if loan pass-through is weak and credit spreads on borrowing widen?',
         '**What does it do to margins and returns** in FY27E and FY28E?',
         '**Which names are best placed** after allowing for valuation, return on equity, growth and credit cost?'])
sub('The answer in one table')
pb = 4.4
table_ex('NBFCs against banks on the theme', 'Sunidhi Research. Bank figures are from our PSU and private bank rate-cycle workings on the same hike scenarios',
         [['Item', '31 NBFCs', '17 private banks', '9 PSU banks', 'Our reading'],
          ['NII, base case FY27E', f'{bn(b27[4]):+.0f}bn', '+₹68bn', '+₹84bn', 'NBFCs flat in year one'],
          ['NII, base case FY28E', f'+₹{bn(b28[4]):.0f}bn', '+₹79bn', '+₹141bn', 'Smaller gain for NBFCs'],
          ['PAT, base case FY28E', f'+{b28[8] * 100:.1f}%', '+2.2%', '+4.4%', 'Lowest of the three groups'],
          ['NIM, base case FY28E', f'{b28[5]:+.1f}bp', '+5.5bp', '+6.9bp', 'Small'],
          ['Stress case FY28E, PAT', f'{x28[8] * 100:.1f}%', '-4.5%', '-7.0%', 'Both fall'],
          ['Deposit franchise', 'None for most', 'Large', 'Largest', 'Funding reprices faster']],
         [4.2, 3.2, 3.2, 3.2, 4.4], size=8.5, wrap_left=True)
sub('What is different about NBFCs in this cycle', [
    f'**Funding.** Floating-rate bank loans and short-term paper are {w_fb * 100:.0f}% of borrowings across the 31 (weighted by FY27E balances); they reprice within months. Only a few NBFCs take deposits.',
    f'**Loans.** Only {w_fa * 100:.0f}% of the loan book is floating. Housing and a part of diversified books are; vehicle, gold, card, microfinance and small-ticket loans are fixed-rate and reprice only as they turn over, if competition lets them.',
    '**Pass-through.** Housing lenders reset floating loans within one quarter. Gold, card and microfinance lenders face competition from banks and, for microfinance, margin caps, so they pass on less than the whole rise.',
    f'**Valuation.** The 31 trade between {min(v[27] for v in VAL if isinstance(v[27], (int, float))):.1f}x and {max(v[27] for v in VAL if isinstance(v[27], (int, float))):.1f}x FY28E adjusted book value (ABV), so stock selection matters more than the sector call.'])

# =============================================================== 2 rate cycle
chapter('The rate cycle and how it reaches NBFCs')
repo_ch = {'2018-01': 6.0, '2018-06': 6.25, '2018-08': 6.5, '2019-02': 6.25, '2019-04': 6.0, '2019-06': 5.75, '2019-08': 5.4, '2019-10': 5.15, '2020-03': 4.4, '2020-05': 4.0, '2022-05': 4.4,
           '2022-06': 4.9, '2022-08': 5.4, '2022-09': 5.9, '2022-12': 6.25, '2023-02': 6.5, '2025-02': 6.25, '2025-04': 6.0, '2025-06': 5.5, '2025-12': 5.25, '2026-10': 5.5, '2026-12': 6.0}
months = [r[0] for r in RT if r[2] is not None]
repo, cur = [], 6.0
for mth in months:
    cur = repo_ch.get(mth, cur)
    repo.append(cur)
sub('From easing to tightening', [
    'The policy repo rate was cut from 6.50% to 5.25% during 2025. It was raised to 5.50% in October 2026 and to 6.00% on 4 December 2026. Our NBFC models are taken to include neither the December hike nor any further one.',
    'NBFC borrowing costs follow the repo rate through three routes: bank term loans linked to external benchmarks or the marginal cost of funds (MCLR), commercial paper and short debentures priced off treasury-bill and money-market rates, and long-term debentures that reprice only on rollover.'])
c1 = chart_ex('Repo rate and bank lending and term-deposit rates since 2018 (%)', 'RBI, Sunidhi Research', ['Month', 'Repo rate', 'Private bank lending rate, outstanding', 'Private bank term deposit rate, outstanding'],
              [[mlab(m), repo[i], rate[m][2], rate[m][13]] for i, m in enumerate(months)],
              lines([mlab(m) for m in months], [repo, [rate[m][2] for m in months], [rate[m][13] for m in months]], ['Repo rate', 'Lending rate (outstanding)', 'Term deposit rate (outstanding)'], step=6),
              xchart=('line', [1, 2, 3]))
place(c1)
para(f'Bank lending rates are the cost of NBFCs’ largest funding source. The weighted average lending rate on outstanding loans was {rate[LATEST][2]:.2f}% at private banks and {rate[LATEST][1]:.2f}% at PSU banks in October 2026, and fresh loans were priced at {rate[LATEST][8]:.2f}% and {rate[LATEST][7]:.2f}%. The October hike has started to lift both.')
sub('A test from the 2025 cuts')
rows = [['Weighted average (%)', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E'],
        ['Yield on advances'] + [pct(v, 2) for v in yl],
        ['Cost of borrowings'] + [pct(v, 2) for v in cl],
        ['Spread'] + [pct(yl[j] - cl[j], 2) for j in range(5)]]
table_ex('Yield, cost and spread of the 31 NBFCs', 'Company, Sunidhi Research. Interest income over average advances; finance cost over average borrowings; weighted by balances. FY27E-28E are before the December hike', rows, [6.0] + [2.4] * 5, size=8.5)
dy = (yl[2] - yl[1]) * 1e4; dc = (cl[2] - cl[1]) * 1e4
para(f'In FY26, when the repo rate was cut by 100bp, the weighted yield of the group moved {dy:+.0f}bp and its cost of borrowings {dc:+.0f}bp. {"Yields and costs fell by about the same amount, so spreads held; in a rising-rate year the same symmetry would hold only if loans reprice as fast as borrowings." if abs(dc - dy) < 10 else ("Costs fell faster than yields, which is why margins held up." if dc < dy else "Yields fell faster than costs.")} The speed difference between loans and borrowings is the whole story of this report.')
sub('NBFC credit and the rest of the system', [
    f'RBI data on major NBFCs and housing finance companies show credit of ₹{NBFC_TOT[4] / 1000:.1f}tn in October 2026, up {NBFC_TOT[6] * 100:.1f}% from a year earlier against {BVN[0][2] * 100:.1f}% for banks. Retail loans are {rbi["Retail Loans"][8] * 100:.0f}% of NBFC credit.'])
secs = ['Industry', 'Services', 'Retail Loans', 'Housing Loans (incl. HFCs)', 'Vehicle Loans', 'Loans against Gold Jewellery']
lab_ = ['Industry (incl. infrastructure)', 'Services', 'Retail loans', 'of which housing', 'of which vehicle', 'of which gold']
a = chart_ex('NBFC credit by sector, October 2026 (₹ tn)', 'RBI, Sunidhi Research', ['Sector', '₹ tn'], [[l, rbi[s][4] / 1000] for l, s in zip(lab_, secs)],
             bars(lab_, [[rbi[s][4] / 1000 for s in secs]], [''], fmt='{:.1f}', rot=30), full=False, xchart=('bar', [1]), fmt='0.0')
b = chart_ex('NBFC credit growth by sector, October 2026 (% yoy)', 'RBI, Sunidhi Research', ['Sector', 'yoy %'], [[l, rbi[s][6] * 100] for l, s in zip(lab_, secs)],
             bars(lab_, [[rbi[s][6] * 100 for s in secs]], [''], fmt='{:.0f}', rot=30), full=False, xchart=('bar', [1]), fmt='0.0')
place(a, b)
rows = [['Category', 'NBFC growth (%)', 'Bank growth (%)', 'NBFC less banks (points)']]
for r in BVN[:8]:
    if r[1] is not None and r[2] is not None:
        rows.append([r[0], pct(r[1]), pct(r[2]), sg((r[1] - r[2]) * 100)])
table_ex('Year-on-year credit growth: NBFCs and banks, October 2026', 'RBI, Sunidhi Research. NBFC retail is compared with bank personal loans', rows, [6.4, 3.8, 3.8, 4.2], size=8.5)
para(f'Gold loans grew {rbi["Loans against Gold Jewellery"][6] * 100:.0f}% and vehicle loans {rbi["Vehicle Loans"][6] * 100:.0f}% at NBFCs, so the books most exposed to fixed-rate pricing are also the fastest growing. This raises the share of new, current-rate business in the portfolio and helps repricing, but it also raises dependence on market funding.')

# =============================================================== 3 funding and loan mix
chapter('Funding and loan mix')
sub('Balance sheet growth', [
    f'The 31 NBFCs had advances of ₹{ADV_H[2] / 1000:.1f}tn at the end of FY26 and we estimate ₹{ADV_H[3] / 1000:.1f}tn in FY27E and ₹{ADV_H[4] / 1000:.1f}tn in FY28E, a growth rate of about {adv_g * 100:.0f}% a year. Borrowings rise from ₹{BOR_H[2] / 1000:.1f}tn to ₹{BOR_H[4] / 1000:.1f}tn. Most of this funding needs to be raised or rolled over in a higher-rate market.'])
place(chart_ex('Advances: growth FY26-FY28E, annual rate (%)', 'Company, Sunidhi Research', ['NBFC', 'CAGR %'], [[SH[i], cg(i, 'adv')] for i in range(N)],
               bars(SH, [[cg(i, 'adv') for i in range(N)]], [''], fmt='{:.0f}', rot=60), xchart=('bar', [1]), fmt='0.0'))
rows = [['NBFC', 'Advances FY26 (₹bn)', 'Advances FY28E (₹bn)', 'Borrowings FY26 (₹bn)', 'Borrowings FY28E (₹bn)', 'Debt / net worth FY26 (x)', 'Debt / net worth FY28E (x)']]
for i in order:
    d = D6[NB[i]]
    rows.append([star(i), f0(bn(d['adv'][3])), f0(bn(d['adv'][5])), f0(bn(d['borr'][3])), f0(bn(d['borr'][5])), f1(d['borr'][3] / d['nw'][3]), f1(d['borr'][5] / d['nw'][5])])
table_ex('Size and leverage', 'Company, Sunidhi Research. * mix assumed by us. Borrowings include deposits where the company takes them', rows, [4.8] + [2.23] * 6, size=7.5)
sub('Funding mix: what reprices', [
    'We split each NBFC’s borrowings into floating-rate loans linked to a benchmark, fixed-rate borrowing with a maturity under one year (mostly commercial paper and short loans), and longer fixed-rate borrowing. The first two reprice within a year; the third reprices only as it matures. For 16 NBFCs the split is the Q1FY27 disclosed mix; for 15 it is our assumption.'])
place(chart_ex('Borrowing mix: floating, short fixed and long fixed (%)', 'Company, Sunidhi Research. Mix assumed by us for 15 NBFCs', ['NBFC', 'Floating', 'Fixed under 1 year', 'Fixed over 1 year'],
               [[SH[i], INP[i][2] * 100, INP[i][3] * 100, INP[i][4] * 100] for i in order],
               bars([SH[i] for i in order], [[INP[i][2] * 100 for i in order], [INP[i][3] * 100 for i in order], [INP[i][4] * 100 for i in order]], ['Floating', 'Fixed under 1 year', 'Fixed over 1 year'], stacked=True, rot=60), xchart=('bar', [1, 2, 3]), fmt='0.0', stacked=True))
place(chart_ex('Loan mix: floating-rate share of advances (%)', 'Company, Sunidhi Research. Mix assumed by us for 15 NBFCs', ['NBFC', 'Floating loans (%)'], [[SH[i], INP[i][5] * 100] for i in order],
               bars([SH[i] for i in order], [[INP[i][5] * 100 for i in order]], [''], fmt='{:.0f}', rot=60), xchart=('bar', [1]), fmt='0'))
rows = [['NBFC', 'Floating loans (%)', 'Fixed loans (%)', 'Floating borrowings (%)', 'Fixed under 1 yr (%)', 'Fixed over 1 yr (%)', 'Floating less floating (pts)', 'Basis']]
for i in order:
    r = INP[i]
    rows.append([NB[i], pct(r[5], 0), pct(r[6], 0), pct(r[2], 0), pct(r[3], 0), pct(r[4], 0), f'{(r[5] - r[2] - r[3]) * 100:+.0f}', 'Assumed' if ASSUMED[i] else 'Q1FY27'])
table_ex('Mix by NBFC', 'Company, Sunidhi Research. Last column of figures = floating loans less floating and short-term fixed borrowings, in percentage points of each side', rows, [4.6, 1.8, 1.8, 2.0, 1.9, 1.9, 2.4, 1.8], size=7.5)
sub('The 12-month repricing gap', [
    f'Counting what reprices within 12 months (floating loans and the turning part of fixed loans against floating, short fixed and rolling long-term borrowing), the 31 NBFCs have {ast_rep / sum_assets * 100:.0f}% of loans and {liab_rep / sum_borr * 100:.0f}% of borrowings repricing. The net gap is {gap_tot / sum_assets * 100:.1f}% of assets under management (AUM): slightly asset-sensitive, with a wide range.'])
place(chart_ex('Twelve-month repricing gap, % of AUM (negative = gains when rates rise)', 'Company, Sunidhi Research', ['NBFC', 'Gap %'], [[SH[i], LAD[i][7] * 100] for i in RANK],
               bars([SH[i] for i in RANK], [[LAD[i][7] * 100 for i in RANK]], [''], fmt='{:.0f}', rot=60), xchart=('bar', [1]), fmt='0.0'))

# =============================================================== 4 margins
chapter('Net interest margin: where NBFCs stand')
sub('Yields, costs and spreads', [
    f'The group’s weighted yield on advances was {yl[1] * 100:.1f}% in FY25 and {yl[2] * 100:.1f}% in FY26. Cost of borrowings was {cl[1] * 100:.1f}% and {cl[2] * 100:.1f}%. These are computed the same way for every company from the models (interest income over average advances; finance cost over average borrowings), so they can differ from company-reported yields and from the NIM measure below.'])
gl = ['Housing finance', 'Diversified', 'Vehicle finance', 'Gold finance', 'Microfinance']
gsel = lambda g: [i for i in ALL if GRP[i] == g]
GY = {g: [wavg(gsel(g), 0, y) * 100 for y in range(1, 6)] for g in GROUPS}
GC = {g: [wavg(gsel(g), 1, y) * 100 for y in range(1, 6)] for g in GROUPS}
rows = [['Group', 'Yield FY25', 'Yield FY26', 'Yield FY28E', 'Cost FY25', 'Cost FY26', 'Cost FY28E', 'Spread FY26', 'Spread FY28E']]
for g in GROUPS:
    rows.append([g, f2(GY[g][1]), f2(GY[g][2]), f2(GY[g][4]), f2(GC[g][1]), f2(GC[g][2]), f2(GC[g][4]), f2(GY[g][2] - GC[g][2]), f2(GY[g][4] - GC[g][4])])
table_ex('Yield, cost of borrowings and spread by group (%)', 'Company, Sunidhi Research. Balance-weighted; FY28E is before the rate hikes in this report', rows, [4.4] + [1.72] * 8, size=8)
FULLH = 2.7
sub('Reading the margin picture', [
    'Housing lenders earn the lowest spreads (about 2% to 6%), so a small change in funding cost matters most to them; microfinance, small-ticket and card lenders earn 10% to 16% and are better cushioned. Our estimates already allow for gradual compression in housing spreads as competition rises.',
    'The December hike is not in these numbers. The next section adds it.'])

place(chart_ex('Weighted spread by group: FY26 and FY28E (%)', 'Company, Sunidhi Research', ['Group', 'FY26', 'FY28E'], [[g, GY[g][2] - GC[g][2], GY[g][4] - GC[g][4]] for g in GROUPS],
               bars(GROUPS, [[GY[g][2] - GC[g][2] for g in GROUPS], [GY[g][4] - GC[g][4] for g in GROUPS]], ['FY26', 'FY28E'], fmt='{:.1f}', rot=20), xchart=('bar', [1, 2]), fmt='0.00'))
rows = [['NBFC', 'Yield FY26', 'Yield FY28E', 'Cost FY26', 'Cost FY28E', 'Spread FY26', 'Spread FY28E', 'NIM FY26', 'NIM FY28E']]
for i in order:
    h = lambda k, y: pct(hist_val(i, k, y), 2) if isinstance(hist_val(i, k, y), (int, float)) else 'n.a.'
    rows.append([star(i), h(0, 3), h(0, 5), h(1, 3), h(1, 5), h(2, 3), h(2, 5), pct(vf(i, 'nim', 2), 2), pct(vf(i, 'nim', 4), 2)])
table_ex('Margin by NBFC (%)', 'Company, Sunidhi Research. Yield, cost and spread are our computation on a common basis; NIM is the house model measure (net interest income over average interest-earning assets)', rows, [4.8] + [1.675] * 8, size=7.5)
FULLH = 2.0
place(chart_ex('Yield on advances: FY26 and FY28E (%)', 'Company, Sunidhi Research', ['NBFC', 'FY26', 'FY28E'], [[SH[i], (hist_val(i, 0, 3) or 0) * 100, (hist_val(i, 0, 5) or 0) * 100] for i in order],
               bars([SH[i] for i in order], [[(hist_val(i, 0, 3) or 0) * 100 for i in order], [(hist_val(i, 0, 5) or 0) * 100 for i in order]], ['FY26', 'FY28E'], fmt='{:.0f}', rot=60), xchart=('bar', [1, 2]), fmt='0.0'))
place(chart_ex('Cost of borrowings: FY26 and FY28E (%)', 'Company, Sunidhi Research', ['NBFC', 'FY26', 'FY28E'], [[SH[i], (hist_val(i, 1, 3) or 0) * 100, (hist_val(i, 1, 5) or 0) * 100] for i in order],
               bars([SH[i] for i in order], [[(hist_val(i, 1, 3) or 0) * 100 for i in order], [(hist_val(i, 1, 5) or 0) * 100 for i in order]], ['FY26', 'FY28E'], fmt='{:.0f}', rot=60), xchart=('bar', [1, 2]), fmt='0.0'))
place(chart_ex('Net interest margin: FY26 and FY28E (%)', 'Company, Sunidhi Research. House model definition', ['NBFC', 'FY26', 'FY28E'], [[SH[i], (vf(i, 'nim', 2) or 0) * 100, (vf(i, 'nim', 4) or 0) * 100] for i in order],
               bars([SH[i] for i in order], [[(vf(i, 'nim', 2) or 0) * 100 for i in order], [(vf(i, 'nim', 4) or 0) * 100 for i in order]], ['FY26', 'FY28E'], fmt='{:.0f}', rot=60), xchart=('bar', [1, 2]), fmt='0.0'))

# =============================================================== 5 sensitivity
chapter('What the rate hikes do to margins')
sub('How the money moves', [
    'A repo hike works through three channels. Floating-rate loans and floating or short-term borrowings reset within the first quarters. Fixed-rate loans reprice only as the book turns over, and only as far as competition allows. Long-term fixed borrowing reprices when it is rolled over. The effect on NII in any year is the extra interest on loans less the extra cost of borrowing. The full method, with a worked example, is in the section on workings and assumptions.'])
sc_rows = [['Scenario', 'What it assumes'],
           ['Upside', 'Hikes of 50bp (December) and 50bp (February). Full pass-through to floating loans and to new fixed-rate loans (within each product’s limit). No extra credit spread.'],
           ['Base', 'Hikes of 50bp and 25bp. Full pass-through to floating loans, 90% to new fixed-rate loans, no extra credit spread.'],
           ['Stress', 'Hikes of 50bp and 25bp. 85% pass-through to floating loans, 70% to new fixed-rate loans, and a 25bp rise in the credit spread on all repricing borrowing from December.']]
table_ex('Three scenarios', 'Sunidhi Research. The hike path is the same as in our PSU and private bank works, so the three can be compared', sc_rows, [2.4, 15.8], size=8.5, wrap_left=True)
rows = [['NBFC', 'NII FY27E (₹bn)', 'NII FY28E (₹bn)', 'NIM FY27E (bp)', 'NIM FY28E (bp)', 'PBT FY27E (%)', 'PBT FY28E (%)', 'PAT FY28E (%)']]
for i in order:
    x, y = SB27[i], SB28[i]
    rows.append([star(i), sg(bn(x[4])), sg(bn(y[4])), sg(x[5]), sg(y[5]), sp(x[6]), sp(y[6]), sp(y[8])])
rows.append(['31 NBFCs', sg(bn(b27[4])), sg(bn(b28[4])), sg(b27[5]), sg(b28[5]), sp(b27[6]), sp(b28[6]), sp(b28[8])])
table_ex('Base case: change against our current estimates', 'Sunidhi Research. * mix assumed by us. NIM effect is over average total assets', rows, [5.0] + [1.88] * 7, size=7.5, bold_rows=(N + 1,))
place(chart_ex('Base case: change in FY28E PBT by NBFC (%)', 'Sunidhi Research', ['NBFC', 'PBT effect %'], [[SH[i], SB28[i][6] * 100] for i in RANK],
               bars([SH[i] for i in RANK], [[SB28[i][6] * 100 for i in RANK]], [''], fmt='{:.0f}', rot=60), xchart=('bar', [1]), fmt='0.0'))
place(chart_ex('Change in FY28E PBT by scenario (%)', 'Sunidhi Research', ['NBFC', 'Upside', 'Base', 'Stress'], [[SH[i], SU28[i][6] * 100, SB28[i][6] * 100, SS28[i][6] * 100] for i in RANK],
               bars([SH[i] for i in RANK], [[SU28[i][6] * 100 for i in RANK], [SB28[i][6] * 100 for i in RANK], [SS28[i][6] * 100 for i in RANK]], ['Upside', 'Base', 'Stress'], fmt='{:.0f}', rot=60), xchart=('bar', [1, 2, 3]), fmt='0.0'))
rows = [['Case', 'NII (₹bn)', 'NIM (bp)', 'PAT (₹bn)', 'PBT (%)', 'PAT (%)']]
for nm, t in [('Upside FY27E', u27), ('Upside FY28E', u28), ('Base FY27E', b27), ('Base FY28E', b28), ('Stress FY27E', x27), ('Stress FY28E', x28)]:
    rows.append([nm, sg(bn(t[4]), 0), sg(t[5]), sg(bn(t[7]), 0), sp(t[6]), sp(t[8])])
table_ex('31 NBFCs: all scenarios', 'Sunidhi Research', rows, [5, 2.6, 2.6, 2.6, 2.6, 2.6], size=8.5)
pos_ = [SH[i] for i in RANK if SB28[i][4] > 0]; neg_ = [SH[i] for i in RANK if SB28[i][4] < 0]
sub('Reading the results', [
    f'In the base case FY28E NII rises at {len(pos_)} of the 31 NBFCs and falls at {len(neg_)}. FY27E is flat for the group because only part of the year carries the hikes and fixed-rate books have not yet repriced, while borrowing costs have.',
    f'The sign flips with pass-through. The stress case turns the sector result to a loss of ₹{abs(bn(x28[4])):.0f}bn in FY28E ({x28[6] * 100:+.1f}% of PBT). Only {sum(1 for i in range(N) if SS28[i][6] > 0)} NBFCs still gain. **The size of the hikes matters less than how fully lenders can pass them on.**'])
sub('Size of the hike and pass-through')
rows = [['Total further hike / loan pass-through'] + [f'{x * 100:.0f}%' for x in GR['A'][0][1:5]]] + [[f'{r[0]:.0f}bp'] + [f0(v) for v in r[1:5]] for r in GR['A'][1:]]
table_ex('Change in FY28E NII (₹ cr): size of hikes against pass-through to loans', 'Sunidhi Research. New fixed-rate loans at 90% of the pass-through shown; borrowings fully repriced', rows, [7, 2.8, 2.8, 2.8, 2.8], size=8.5)
rows = [['Total further hike / loan pass-through'] + [f'{x * 100:.0f}%' for x in GR['C'][0][1:5]]] + [[f'{r[0]:.0f}bp'] + [sg(v * 100) for v in r[1:5]] for r in GR['C'][1:]]
table_ex('The same, as % of FY28E PBT', 'Sunidhi Research', rows, [7, 2.8, 2.8, 2.8, 2.8], size=8.5)
rows = [['Total further hike / extra credit spread (bp)'] + [f'{x}bp' for x in GR['B'][0][1:5]]] + [[f'{r[0]:.0f}bp'] + [f0(v) for v in r[1:5]] for r in GR['B'][1:]]
table_ex('Change in FY28E NII (₹ cr): size of hikes against wider credit spreads', 'Sunidhi Research. Full pass-through to loans, new fixed-rate loans at 90%', rows, [7, 2.8, 2.8, 2.8, 2.8], size=8.5)
para(f'Reading across the first table, the 31 NBFCs break even on a 75bp rise if floating loans pass on about {pt_be * 100:.0f}% of it. **A 25bp rise in credit spreads on borrowing costs the group about ₹{abs(bn(GR["B"][3][3] - GR["B"][3][1])):.0f}bn, four times what the 75bp rise adds; a rise of only about {GR["B"][3][1] / abs(GR["B"][3][3] - GR["B"][3][1]) * 25:.0f}bp erases the base-case gain.** Rising rates and weaker credit sentiment usually arrive together, which is why the stress case is negative.')
sub('By business group')
rows = [['Group', 'NBFCs', 'FY28E loans (₹bn)', 'Floating loans (%)', 'Floating borrowings (%)', 'Base FY27E NII (₹bn)', 'Base FY28E NII (₹bn)', 'Base PBT FY28E (%)', 'Stress PBT FY28E (%)', 'Upside PBT FY28E (%)']]
for r in SEG:
    rows.append([r[0], f'{r[1]:.0f}', f0(bn(r[2])), pct(r[3], 0), pct(r[4], 0), sg(bn(r[5])), sg(bn(r[6])), sp(r[7]), sp(r[9]), sp(r[11])])
table_ex('Rate effect by business group', 'Company, Sunidhi Research. Floating borrowings include fixed borrowing under one year', rows, [3.3, 1.2] + [1.7] * 8, size=7.5)
place(chart_ex('Change in FY28E PBT by business group (%)', 'Sunidhi Research', ['Group', 'Upside', 'Base', 'Stress'], [[r[0], r[11] * 100, r[7] * 100, r[9] * 100] for r in SEG],
               bars([r[0] for r in SEG], [[r[11] * 100 for r in SEG], [r[7] * 100 for r in SEG], [r[9] * 100 for r in SEG]], ['Upside', 'Base', 'Stress'], fmt='{:.1f}', rot=20), xchart=('bar', [1, 2, 3]), fmt='0.0'))
rows = [['NBFC', 'AUM FY27E (₹bn)', 'Assets repricing in 12m (₹bn)', 'Borrowings repricing in 12m (₹bn)', 'Gap (₹bn)', 'Gap (% of AUM)', 'NII effect of +25bp (₹bn)', 'of FY28E PBT (%)', 'NII effect of +100bp (₹bn)']]
for i in RANK:
    r = LAD[i]
    rows.append([star(i), f0(bn(r[2])), f0(bn(r[4])), f0(bn(r[5])), sg(bn(r[6]), 0), sg(r[7] * 100, 0), sg(bn(r[8])), sp(r[11]), sg(bn(r[10]))])
rows.append(['31 NBFCs', f0(bn(sum_assets)), f0(bn(ast_rep)), f0(bn(liab_rep)), sg(bn(gap_tot), 0), sg(gap_tot / sum_assets * 100, 1), sg(bn(-gap_tot * 25 / 10000)), sp(-gap_tot * 25 / 10000 / pbt28), sg(bn(-gap_tot * 100 / 10000))])
table_ex('Twelve-month repricing gap and a parallel rise in rates', 'Sunidhi Research. FY27E closing balances; full pass-through; no volume or credit-cost effect. Negative gap = gains when rates rise', rows, [4.2] + [1.75] * 8, size=7.5, bold_rows=(N + 1,))

# =============================================================== 6 earnings, AQ, capital
chapter('Earnings, asset quality and capital')
sub('Profit growth', [
    f'PAT of the 31 NBFCs (aggregate of our models, with merger and restatement effects in some names) was ₹{PAT_H[2] / 1000:.2f}tn in FY26. We estimate ₹{PAT_H[3] / 1000:.2f}tn in FY27E (+{(PAT_H[3] / PAT_H[2] - 1) * 100:.0f}%) and ₹{PAT_H[4] / 1000:.2f}tn in FY28E (+{(PAT_H[4] / PAT_H[3] - 1) * 100:.0f}%), before the December hike. The largest increases between FY26 and FY28E are at ' + ', '.join(f'{SH[i]} (₹{bn(MDt[i][12] - MDt[i][10]):.0f}bn)' for i in sorted(range(N), key=lambda i: -(MDt[i][12] - MDt[i][10]))[:5]) + '.'])
yrs = ['FY24', 'FY25', 'FY26', 'FY27E', 'FY28E']
def agchart(title, series):
    return chart_ex(title, 'Company, Sunidhi Research', ['Year', 'Value'], [[y, series[i]] for i, y in enumerate(yrs)], bars(yrs, [series], [''], fmt='{:.0f}'), full=False, xchart=('bar', [1]), fmt='0')
place(agchart('Net interest income (₹ bn)', NII_H), agchart('Profit before tax (₹ bn)', PBT_H))
place(agchart('Profit after tax (₹ bn)', PAT_H), agchart('Advances (₹ bn)', ADV_H))
def vch(title, key, fmt, y0=2, y1=4, mult=100):
    return chart_ex(title, 'Company, Sunidhi Research', ['NBFC', 'FY26', 'FY28E'], [[SH[i], (vf(i, key, y0) or 0) * mult, (vf(i, key, y1) or 0) * mult] for i in order],
                    bars([SH[i] for i in order], [[(vf(i, key, y0) or 0) * mult for i in order], [(vf(i, key, y1) or 0) * mult for i in order]], ['FY26', 'FY28E'], fmt=fmt, rot=60), xchart=('bar', [1, 2]), fmt='0.00')
for t_, k_, f_ in [('Credit cost (%)', 'cc', '{:.1f}'), ('Net NPA ratio (%)', 'nnpa', '{:.1f}'), ('Return on average assets (%)', 'roa', '{:.1f}'), ('Return on equity (%)', 'roe', '{:.0f}'), ('Capital adequacy ratio (%)', 'crar', '{:.0f}')]:
    place(vch(t_, k_, f_))
sub('Asset quality and capital', [
    'Higher rates raise the instalment burden on floating-rate borrowers, mostly in housing and loan-against-property books, and squeeze small borrowers in microfinance and small-ticket loans if costs rise faster than income. Credit cost is not changed in our rate scenarios; the stress case is therefore a lower bound on the damage if credit quality also weakens.',
    f'Capital is comfortable at most NBFCs: capital adequacy of the 31 ranges from {min(vf(i, "crar", 2) for i in range(N) if vf(i, "crar", 2)) * 100:.0f}% to {max(vf(i, "crar", 2) for i in range(N) if vf(i, "crar", 2)) * 100:.0f}% in FY26. Housing lenders hold the most capital relative to risk; debt to net worth is highest at Chola, LIC Housing and Canfin (6.4x to 6.9x in FY26). Sammaan Capital is a recovery case and its FY26 figures include large one-offs.'])
rows = [['NBFC', 'Credit cost FY26 (%)', 'Credit cost FY28E (%)', 'Net NPA FY26 (%)', 'Net NPA FY28E (%)', 'CRAR FY26 (%)', 'CRAR FY28E (%)', 'RoA FY28E (%)', 'RoE FY28E (%)']]
for i in order:
    rows.append([star(i), pct(vf(i, 'cc', 2), 2), pct(vf(i, 'cc', 4), 2), pct(vf(i, 'nnpa', 2), 2), pct(vf(i, 'nnpa', 4), 2), pct(vf(i, 'crar', 2)), pct(vf(i, 'crar', 4)), pct(vf(i, 'roa', 4), 2), pct(vf(i, 'roe', 4))])
table_ex('Credit cost, asset quality, capital and returns', 'Company, Sunidhi Research. House model definitions; * mix assumed by us', rows, [4.8] + [1.675] * 8, size=7.5)

# =============================================================== 7 valuation
chapter('Valuation and view')
def scatter(ax):
    for i in range(N):
        x, y = (vf(i, 'roe', 4) or 0) * 100, VAL[i][27]
        if isinstance(y, (int, float)):
            ax.scatter(x, y, color=RED, s=24)
            ax.annotate(SH[i], (x, y), fontsize=6.5, xytext=(3, 2), textcoords='offset points')
    ax.set_xlabel('RoE FY28E (%)')
    ax.set_ylabel('P/ABV FY28E (x)')
place(chart_ex('P/ABV against return on equity, FY28E', 'Company, Sunidhi Research. Prices of 11 December 2026', ['NBFC', 'RoE FY28E (%)', 'P/ABV FY28E (x)'], [[SH[i], (vf(i, 'roe', 4) or 0) * 100, VAL[i][27]] for i in range(N) if isinstance(VAL[i][27], (int, float))], scatter))
rows = [['NBFC', 'P/ABV FY28E (x)', 'RoE FY28E (%)', 'Loan CAGR FY26-28E (%)', 'Base rate effect on FY28E PBT (%)', 'Credit cost FY28E (%)', 'Weighted score', 'Screen rank']]
for i in SRK:
    rows.append([star(i), f2(pabv[i]) if pabv[i] else 'n.a.', pct(roe28[i]), f1(gro[i]), sp(ratef[i]), pct(ccst[i], 2), f1(score[i]), str(srk[i])])
table_ex('Comparison screen', 'Sunidhi Research. Weights: valuation 30, RoE 30, loan growth 20, rate benefit 10, credit cost 10. Standalone P/ABV; missing data ranked at the median', rows, [4.8] + [1.91] * 7, size=7.5)
sub('Our view', [
    'The rate cycle alone is not a reason to buy the NBFC group. The base-case profit gain is small, the sign depends on pass-through, and credit spreads can reverse it. Housing lenders gain the most from the hikes, but their margins are thin and valuations already reflect it for several names; fixed-rate lenders lose, though their wider spreads and strong growth cushion returns.',
    f'**LIC Housing Finance** (BUY, target ₹735) is the clearest beneficiary: {INP[ix["LIC Housing Finance"]][5] * 100:.0f}% of loans are floating and the model shows a base-case FY28E PBT gain of {SB28[ix["LIC Housing Finance"]][6] * 100:.0f}% and a stress-case gain of {SS28[ix["LIC Housing Finance"]][6] * 100:.1f}%. It trades at {VAL[ix["LIC Housing Finance"]][27]:.2f}x FY28E ABV. This report does not change the target.',
    f'On the screen the highest-ranked names are {", ".join(NB[i] for i in SRK[:5])}. The lowest are {", ".join(NB[i] for i in SRK[-3:])}. The screen mixes a short-term rate view with valuation and returns and is a comparison tool, not a rating.'])
views = {
    'LIC Housing Finance': 'Almost all loans floating and about half of borrowings fixed for over a year. The largest base-case gain and the only large NBFC that gains in the stress case. Margin is thin.',
    'PNB Housing Finance': 'All loans floating and 70% of borrowings floating; the gain is smaller than at LIC because more of its funding reprices.',
    'Canfin Homes': 'Floating loans and floating borrowings; low spread leaves the gain sensitive to pass-through.',
    'Home First Finance': 'Both loans and borrowings are almost all floating, so the gain is small (about 2% of PBT) and depends on how fast resets pass through.',
    'Aavas Financiers': 'Roughly balanced; a small positive effect in FY28E.',
    'Aptus Value Housing': 'Fixed-rate loans in an HFC wrapper; low floating share makes the effect slightly negative.',
    'Bajaj Housing Finance': 'Almost all loans floating; the second-largest gain, but the funding mix is our assumption.',
    'Aadhar Housing Finance': 'Mostly floating loans; a gain in the base case, a small loss in the stress case. Mix assumed by us.',
    'India Shelter Finance': 'Floating loans and reset yields help; mix assumed by us.',
    'Repco Home Finance': 'Mostly floating loans and still gains in the stress case; mix assumed by us.',
    'Bajaj Finance': 'Mixed book, deposits and AAA funding; the effect is a modest positive.',
    'Aditya Birla Capital': '70% floating loans and 56% floating borrowings give a good base-case gain; diversified lender; large loss in the stress case.',
    'L&T Finance': 'Mostly fixed-rate retail loans against floating funding; the effect is negative.',
    'Tata Capital': 'Half the book floating; a good base-case gain. Mix assumed by us.',
    'Piramal Finance': 'Mixed book with 45% floating loans; a small gain in the base case and a large loss in the stress case. Mix assumed by us.',
    'Poonawalla Fincorp': 'Floating loans and floating borrowings are both about 45-50%, so the gain is small. Mix assumed by us.',
    'IIFL Finance': 'Gold and housing mix; the effect is small. Mix assumed by us.',
    'Sammaan Capital': 'Recovery case; model figures for FY27E are distorted by one-offs. Mix assumed by us.',
    'Capri Global Capital': 'Less than half the book floating against 65% floating funding; a negative effect. Mix assumed by us.',
    'Cholamandalam Investment': 'Vehicle and MSME lender with fixed-rate loans and a floating-heavy funding mix; negative effect.',
    'Shriram Finance': 'All loans fixed-rate but funding is mostly fixed too; the effect is small and negative.',
    'Mahindra & Mahindra Financial': 'Fixed-rate vehicle book funded in part by floating borrowing; the largest negative effect in the group.',
    'Sundaram Finance': 'Fixed-rate vehicle loans against floating funding; negative effect. Mix assumed by us.',
    'HDB Financial Services': 'Mixed retail book with floating funding; a small negative effect.',
    'Muthoot Finance': 'Short-tenor gold loans reprice fast, but competition limits pass-through; the effect is close to nil.',
    'Manappuram Finance': 'Gold loans with mostly floating funding; a negative effect unless pass-through is strong.',
    'SBI Cards': 'Fixed card yields and mostly floating funding: the largest negative effect, about 5% of PBT.',
    'Five-Star Business Finance': 'High-yield small-ticket loans, all fixed; the effect is small thanks to wide spreads. Mix assumed by us.',
    'CreditAccess Grameen': 'Microfinance with a margin cap; the effect is small and negative. Mix assumed by us.',
    'Satin Creditcare': 'Microfinance with fixed-rate loans and half of borrowings floating; negative effect. Mix assumed by us.',
    'Northern Arc Capital': 'Lending platform with a mixed book; close to nil. Mix assumed by us.'}
assert set(views) == set(NB)
table_ex('NBFC-wise positioning on the theme', 'Company, Sunidhi Research', [['NBFC', 'How it is placed']] + [[NB[i], views[NB[i]]] for i in order], [4.4, 13.8], size=7.5, wrap_left=True)
sub('Common views, tested against our work')
claims = [['Market view', 'Our verdict', 'Evidence'],
          ['NBFCs gain from rate hikes because they lend at floating rates', 'Only housing lenders', f'Floating loans are {w_fa * 100:.0f}% of the 31; housing gains {hsg[7] * 100:.1f}% of FY28E PBT, vehicle lenders lose {abs(vsg[7]) * 100:.1f}%.'],
          ['Fixed-rate lenders can reprice new loans fast', 'Partly', f'We assume 90% pass-through to new fixed-rate loans in the base case and less for gold, card and microfinance; at 70% across the board the group loses.'],
          ['Wider credit spreads are a second-order issue', 'Not supported', f'A 25bp rise in the credit spread on borrowing costs ₹{abs(bn(GR["B"][3][1] - GR["B"][3][3])):.0f}bn in FY28E, about four times what a 75bp rise adds.'],
          ['NBFCs gain more than banks', 'Not supported', f'FY28E base-case PAT effect {b28[8] * 100:+.1f}% against +2.2% for private banks and +4.4% for PSU banks.']]
table_ex('Market views and what our numbers show', 'Sunidhi Research', claims, [5.6, 2.8, 9.8], size=8, wrap_left=True)
sub('What would change our view')
bullets(['**Positive:** further hikes with full pass-through; falling credit spreads; liquidity staying easy; NBFCs raising deposits or long-term fixed funding before the next hike.',
         '**Negative:** wider spreads on NBFC bonds and commercial paper; weak pass-through in gold, card and microfinance; asset-quality stress at small borrowers; slower loan growth as lending rates rise.',
         '**Policy:** any change in the risk weights for bank lending to NBFCs, in external-benchmark reset rules for housing loans, or in margin caps for microfinance.'])

# =============================================================== 8 workings
chapter('Workings and assumptions')
para('This section sets out how every number in the theme is built, so that the reader can test or change it. The workings are in the supporting workbook (NBFC Rising Rate NIM Analysis Q2FY27.xlsx) in Rs crore with live formulas, and are shown here in ₹ bn unless stated. The estimates are those of our in-house models.')
sub('Step 1: starting point')
bullets(['**Universe:** 31 NBFCs and housing finance companies with an in-house model: 11 housing, 9 diversified (including lending platforms and gold-diversified), 4 vehicle, 2 gold, 2 microfinance, 2 MSME and one card issuer.',
         '**Estimates:** FY26 actual and FY27E-FY28E from the Ratios tab of each model, standalone for most (consolidated for Aptus and a few others). The models were saved before the 4 December hike; we take them to include the earlier cycle but not the December move. If a model already assumes part of it, the effect is overstated for that company.',
         '**Loan and funding mix:** the share of floating-rate borrowings, fixed borrowings under one year, and floating-rate loans are the Q1FY27 disclosed mix for 16 NBFCs and our assumption for 15.'])
sub('Step 2: the inputs')
rows = [['NBFC', 'Floating borrowings (%)', 'Fixed < 1 yr (%)', 'Fixed > 1 yr (%)', 'Floating loans (%)', 'Fixed-loan turnover (%)', 'Roll-over of long fixed (%)', 'Repricing ability of fixed loans (%)', 'Basis']]
for i in order:
    r = INP[i]
    rows.append([NB[i], pct(r[2], 0), pct(r[3], 0), pct(r[4], 0), pct(r[5], 0), pct(r[7], 0), pct(r[8], 0), pct(r[10], 0), 'Assumed' if ASSUMED[i] else 'Q1FY27'])
table_ex('Inputs by NBFC', 'Company, Sunidhi Research. Turnover, roll-over and repricing ability are our assumptions for all companies (orange cells in the workbook); the mix is disclosed for 16 and assumed for 15', rows, [4.6, 1.8, 1.6, 1.6, 1.6, 1.7, 1.8, 2.0, 1.5], size=7.5)
WS_IN = wbk['Inputs']
SCN = [[WS_IN.cell(r, c).value for c in range(1, 5)] for r in range(39, 48)]
afmt = lambda lab, v: f'{v:.0f}bp' if 'bp)' in lab else (f'{v * 100:.2f}%' if 'Tax' in lab else f'{v * 100:.0f}%')
table_ex('Scenario assumptions', 'Sunidhi Research', [['Assumption', 'Upside', 'Base', 'Stress']] + [[r[0], afmt(r[0], r[1]), afmt(r[0], r[2]), afmt(r[0], r[3])] for r in SCN], [11.2, 2.3, 2.3, 2.3], size=8)
para('**Timing:** the December hike applies to 32% of FY27 (about four months) and the assumed February hike to 15%; both apply in full in FY28. **Turnover** is the share of the fixed-rate loan book that rolls into new loans each year (about 15% for housing, 35% to 50% for vehicle and diversified retail, 60% to 90% for gold, card and microfinance). **Roll-over** is the share of long-term fixed borrowing that matures each year (25%, 30% where deposits are large). **Repricing ability** is the share of a rate rise that new fixed-rate loans can carry given competition and rate caps (housing 100%, vehicle 80%, gold and microfinance 60%, cards 20%).')
sub('Step 3: the net interest income formula')
table([['Item', 'Calculation'],
       ['A1. Extra income on floating loans', 'Average advances × floating share × pass-through × effective hike'],
       ['A2. Extra income on fixed loans', 'Average advances × fixed share × pass-through × repricing ability × turnover factor × effective hike'],
       ['Turnover factor', 'FY27E: half the yearly turnover (the rolled loans reprice on average mid-year). FY28E: 1.5 times the yearly turnover, capped at 100% (loans rolled in FY27E plus half of FY28E)'],
       ['B. Extra borrowing cost', 'Average borrowings × (floating share + fixed-under-one-year share + long-fixed share × roll-over factor) × effective hike, plus the extra credit spread in the stress case'],
       ['Effective hike', 'FY27E: December hike × 32% + February hike × 15%. FY28E: the full hikes. The same time weights apply to the credit spread'],
       ['Change in NII', 'A1 + A2 − B'],
       ['NIM effect (bp)', 'Change in NII ÷ average total assets'],
       ['Change in PBT, PAT', 'Change in NII as a share of the model’s PBT; PAT at a tax rate of 25.17%']], [4.8, 13.4], size=8.5, wrap_left=True)
# worked example: LIC Housing Finance FY28E base, and FY27E
w_i = ix['LIC Housing Finance']
m = MDt[w_i]; r_ = INP[w_i]
avgA = (m[2] + m[3]) / 2; avgB = (m[5] + m[6]) / 2
hk28 = 50 + 25
fa = avgA * r_[5] * 1.0 * hk28 / 1e4
xa = avgA * r_[6] * 0.9 * r_[10] * min(1, 1.5 * r_[7]) * hk28 / 1e4
fb = avgB * (r_[2] + r_[3] + r_[4] * min(1, 1.5 * r_[8])) * hk28 / 1e4
print('worked', fa, xa, fb, fa + xa - fb, SB28[w_i][4])
assert abs((fa + xa - fb) - SB28[w_i][4]) < 0.5
rows = [['Line', 'Working', '₹ bn'],
        ['Total hike (FY28E, full year)', '50bp (December) + 25bp (February)', f'{hk28}bp'],
        ['Average advances FY27E and FY28E', '', f0(bn(avgA))],
        ['A1. Extra income on floating loans', f'advances × {r_[5] * 100:.0f}% floating × 100% pass-through × {hk28}bp', f1(bn(fa))],
        ['A2. Extra income on fixed loans', f'advances × {r_[6] * 100:.0f}% fixed × 90% × {r_[10] * 100:.0f}% ability × min(100%, 1.5 × {r_[7] * 100:.0f}%) × {hk28}bp', f1(bn(xa))],
        ['Average borrowings FY27E and FY28E', '', f0(bn(avgB))],
        ['Share of borrowings that reprices', f'{r_[2] * 100:.0f}% floating + {r_[3] * 100:.0f}% fixed under 1 year + {r_[4] * 100:.0f}% long fixed × min(100%, 1.5 × {r_[8] * 100:.0f}%)', f'{(r_[2] + r_[3] + r_[4] * min(1, 1.5 * r_[8])) * 100:.1f}%'],
        ['B. Extra borrowing cost', f'borrowings × {(r_[2] + r_[3] + r_[4] * min(1, 1.5 * r_[8])) * 100:.1f}% × {hk28}bp', f1(bn(fb))],
        ['Change in NII', 'A1 + A2 − B', f1(bn(fa + xa - fb))],
        ['Change in PBT', f'change in NII ÷ FY28E PBT of ₹{bn(m[9]):,.0f}bn', f'{SB28[w_i][6] * 100:+.1f}%'],
        ['NIM effect', 'change in NII ÷ average total assets', f'{SB28[w_i][5]:+.1f}bp']]
table_ex('Worked example: LIC Housing Finance, base case FY28E', 'Sunidhi Research', rows, [5.6, 9.8, 2.8], size=8)
sub('Step 4: the 12-month gap and the hike grid')
para('The 12-month gap counts, on FY27E closing balances, the floating loans plus the turning part of the fixed book (turnover × repricing ability) against the floating, short-fixed and rolling long-fixed borrowing. The grids in the section on rate effects reuse the FY28E average balances and shares, vary the size of the hike, the loan pass-through, and the credit spread, and add up all 31 companies. The grid for a 75bp hike at 100% pass-through reproduces the base-case total.')
sub('Step 5: comparison screen')
para('Each NBFC is ranked on five measures: P/ABV FY28E (lower is better, weight 30), RoE FY28E (30), loan growth FY26-28E (20), base-case rate benefit to FY28E PBT (10) and credit cost FY28E (lower is better, 10). The weighted rank gives the score; lower is better. The weights are our choice and change the order.')
sub('Limits of the work')
bullets(['Credit cost, loan growth, fee income, assignment income, treasury gains and hedging are not changed in the rate scenarios. Direct assignment and securitisation income, swaps and caps are not modelled.',
         'The mix is Q1FY27 disclosed for 16 NBFCs (group or consolidated for Bajaj Finance, Aditya Birla Capital, Aptus and Manappuram; our models are standalone) and assumed for 15. Turnover, roll-over and repricing ability are assumptions for all 31.',
         'Housing lenders can reset floating loans with a lag of up to a quarter and a few have fixed-rate or periodic-reset loans; the time weights ignore this. Gold-loan and microfinance pass-through is capped by competition and regulation.',
         'FY26A figures of Sammaan Capital include a large exceptional item, and its FY27E net interest income depends on how its model treats the derecognition gain. Mergers (Tata Capital, L&T Finance, Piramal, Aditya Birla Capital) and listing events change the base in some years.',
         'LIC Housing Finance, Canfin Homes and Repco Home Finance are older-format models; their yields and costs are computed on the common basis used here.'])

# =============================================================== 9 company pages
chapter('Company-wise financial summary')
para('Standalone unless stated, year ending 31 March. ₹ bn unless stated; ratios in %. FY25-FY26 actual, FY27E-FY28E our estimates (before the 4 December hike). Yield, cost and spread are on the common basis described above; NIM, credit cost, NPA, capital, RoA and RoE follow each company’s model.', size=9)
CO = lambda n: n
def company_rows(i):
    d = D6[NB[i]]; v = VJ[NB[i]]; yrs_ = (2, 3, 4, 5)       # data6 indices FY25..FY28
    vy = (1, 2, 3, 4)
    out_ = [['Year ending 31 March', 'FY25', 'FY26', 'FY27E', 'FY28E']]; bold = []
    def sec(t):
        out_.append([t, '', '', '', '']); bold.append(len(out_) - 1)
    def row(lab, vals):
        out_.append([lab] + vals)
    sec('Profit and loss and balance sheet (₹ bn)')
    row('Interest income', [f0(bn(d['ii'][y])) for y in yrs_])
    row('Finance cost', [f0(bn(d['fc'][y])) for y in yrs_])
    row('Net interest income', [f0(bn(d['nii'][y])) for y in yrs_])
    row('Profit before tax', [f0(bn(d['pbt'][y])) for y in yrs_])
    row('Profit after tax', [f0(bn(d['pat'][y])) for y in yrs_])
    row('Advances', [f0(bn(d['adv'][y])) for y in yrs_])
    row('Borrowings', [f0(bn(d['borr'][y])) for y in yrs_])
    row('Net worth', [f0(bn(d['nw'][y])) for y in yrs_])
    sec('Margins and returns (%)')
    hv = lambda k, y: (lambda x: pct(x, 2) if isinstance(x, (int, float)) else 'n.a.')(hist_val(i, k, y))
    row('Yield on advances', [hv(0, y) for y in (2, 3, 4, 5)])
    row('Cost of borrowings', [hv(1, y) for y in (2, 3, 4, 5)])
    row('Spread', [hv(2, y) for y in (2, 3, 4, 5)])
    row('Net interest margin', [pct(v['nim'][y], 2) for y in vy])
    row('Credit cost', [pct(v['cc'][y], 2) for y in vy])
    row('Net NPA', [pct(v['nnpa'][y], 2) for y in vy])
    row('Capital adequacy', [pct(v['crar'][y]) for y in vy])
    row('Return on assets', [pct(v['roa'][y], 2) for y in vy])
    row('Return on equity', [pct(v['roe'][y]) for y in vy])
    sec('Per share and valuation')
    row('EPS (₹)', [f1(v['eps'][y]) if isinstance(v['eps'][y], (int, float)) else 'n.a.' for y in vy])
    row('Adjusted book value per share (₹)', [f1(v['bvps'][y]) if isinstance(v['bvps'][y], (int, float)) else 'n.a.' for y in vy])
    cmp_ = VAL[i][1]
    row('P/E (x)', [f1(cmp_ / v['eps'][y]) if isinstance(v['eps'][y], (int, float)) and v['eps'][y] > 0 else 'n.a.' for y in vy])
    row('P/ABV (x)', [f2(cmp_ / v['bvps'][y]) if isinstance(v['bvps'][y], (int, float)) and v['bvps'][y] > 0 else 'n.a.' for y in vy])
    sec('Rate sensitivity (change against our estimates)')
    r27, r28 = SEN[('Base', 'FY27E')][i], SEN[('Base', 'FY28E')][i]
    out_.append(['Base case: change in NII (₹ bn)', '', '', sg(bn(r27[4])), sg(bn(r28[4]))])
    out_.append(['Base case: change in PBT (%)', '', '', sp(r27[6]), sp(r28[6])])
    out_.append(['Stress case: change in PBT (%)', '', '', sp(SEN[('Stress', 'FY27E')][i][6]), sp(SEN[('Stress', 'FY28E')][i][6])])
    out_.append(['Upside case: change in PBT (%)', '', '', sp(SEN[('Upside', 'FY27E')][i][6]), sp(SEN[('Upside', 'FY28E')][i][6])])
    return out_, bold
fx = xb.create_sheet('Company_Financials')
fx.column_dimensions['A'].width = 40
for pgi, i in enumerate(order):
    rows, bold = company_rows(i)
    tag = 'BUY, target ₹735' if NB[i] == 'LIC Housing Finance' else 'NR'
    hp = para(f'{NB[i]}  |  CMP ₹{VAL[i][1]:,.1f}  |  {tag}  |  {GRP[i]}', size=11, bold=True, color='8B1E1E', justify=False, after=2, keep=True)
    if pgi % 2 == 0:
        hp.paragraph_format.page_break_before = True
    r = INP[i]
    para(f'{views[NB[i]]} Floating loans {r[5] * 100:.0f}%, floating or short-term borrowings {(r[2] + r[3]) * 100:.0f}%, 12-month gap {LAD[i][7] * 100:+.0f}% of AUM' + (' (mix assumed by us).' if ASSUMED[i] else ' (disclosed Q1FY27 mix).'), size=8.5, after=2, keep=True)
    table(rows, [7.2, 2.75, 2.75, 2.75, 2.75], size=7.5, bold_rows=tuple(bold), keep=False)
    src('Company, Sunidhi Research')
    fx.append([NB[i]]); fx.cell(fx.max_row, 1).font = XF(bold=True, color='8B1E1E')
    for j, rr in enumerate(rows):
        fx.append(rr)
    fx.append([])

# =============================================================== disclaimer
chapter('Disclosures and disclaimer')
disc = open(S + '/disc.txt', encoding='utf-8').read()
body_, tail = disc.split('Sunidhi’s Rating Rationale')
for ln in body_.split('\n')[1:]:
    ln = ln.strip()
    if not ln or ln.startswith('Date'):
        continue
    para(ln, size=8.5, after=4, justify=not ln.startswith(('Analyst Name', 'Tel', 'Email')))
para('Date : 12-12-2026', size=8.5)
para('**Sunidhi’s Rating Rationale**', size=11)
for ln in [x.strip() for x in tail.split('\n')]:
    if ln.startswith(('The price target', 'For a stock', '(For Mid', 'Apart from')):
        para(ln, size=8.5)
    elif ln.startswith(('BUY', 'HOLD', 'SELL')):
        para(re.sub(r'\t+', '    ', ln), size=8.5, after=1, justify=False)
table([['Sunidhi Securities & Finance Ltd.  |  Research Analyst – INH000001329', '', ''],
       ['Kalpataru Inspire, Unit.1, 8th floor, Opp. Grand Hyatt Hotel, Santacruz East, Mumbai-400055', '', ''],
       ['Bombay Stock Exchange (BSE)', 'National Stock Exchange of India Ltd (NSE)', 'Metropolitan Stock Exchange of India Limited (MSEI)'],
       ['Registration no. INZ000169235', 'Registration no. INZ000169235', 'Registration no. INZ000169235'],
       ['Compliance Officer: Mr. Mahesh Desai', 'Phone No: 9122-66771777', 'Email: sunidhi_res@sunidhi.com | www.sunidhi.com']], [6.0, 6.0, 6.2], size=8, wrap_left=True)
tb = doc.tables[-1]
for r_ in (0, 1):
    c = tb.rows[r_].cells
    c0 = c[0].merge(c[2])
    for p in c0.paragraphs[1:]:
        p._p.getparent().remove(p._p)

doc.save(OUT + NAME + '.docx')
for ws in xb.worksheets:
    ws.sheet_view.showGridLines = False
idx.column_dimensions['B'].width = 70
idx.column_dimensions['C'].width = 80
nt = xb.create_sheet('Method_Notes')
nt.column_dimensions['A'].width = 150
nt.append(['Sources, method and limits of the underlying working (full formulas are live in NBFC Rising Rate NIM Analysis Q2FY27.xlsx)'])
nt['A1'].font = XF(bold=True)
for r in range(3, 12):
    v = wbk['Notes'].cell(r, 1).value
    if v:
        nt.append([v]); nt.cell(nt.max_row, 1).alignment = Alignment(wrap_text=True)
xb.save(OUT + 'NBFC Thematic Report_Data and Charts.xlsx')
print('exhibits', EXN[0])
