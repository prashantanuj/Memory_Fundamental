import json, os, re, calendar, datetime as dt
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
G = json.load(open(S + '/gather.json'))
P = json.load(open(S + '/ratios.json'))
OUT = 'D:/AI Work/Misc Research Work/Sector Studies/Private Bank NIM and Treasury Analysis/Thematic Report/'
CH = OUT + 'Charts/'
os.makedirs(CH, exist_ok=True)
NAME = 'Private Banks NIM and Treasury_Thematic Report_Sunidhi10122026'
PAGES = json.load(open(S + '/pages.json')) if os.path.exists(S + '/pages.json') else {}

RED, TAN, ORG, DARK, GREY, BROWN = '#E8736B', '#CDB09C', '#F2A65A', '#8B1E1E', '#8C8C8C', '#7A5C4A'
PAL = [RED, TAN, ORG, GREY, BROWN, DARK]
plt.rcParams.update({'font.family': 'Calibri', 'font.size': 8, 'axes.spines.top': False, 'axes.spines.right': False,
                     'axes.spines.left': False, 'axes.grid': True, 'axes.grid.axis': 'y', 'grid.color': '#E5E5E5', 'axes.axisbelow': True})

exec(open(S + '/helpers.py', encoding='utf-8').read())

# ---------------------------------------------------------------- data
W, PW = G['w'], G['psu']
MDR = [r for r in W['Model_Data'][4:] if r and r[0]]
BANKS = [r[0] for r in MDR if not str(r[0]).startswith('17')]
N = len(BANKS)
assert N == 17
MD = {r[0]: r for r in MDR}
TOT = MD['17 private banks']
KEY = ['ICICI', 'HDFC', 'Axis', 'Kotak', 'Federal', 'KVB', 'CUB', 'SIB', 'TMB', 'DCB', 'Karnataka', 'IndusInd', 'RBL', 'Yes', 'Bandhan', 'AU', 'IDFC']
SHORT = ['ICICI', 'HDFC', 'Axis', 'Kotak', 'Federal', 'KVB', 'CUB', 'SIB', 'TMB', 'DCB', 'KBL', 'IndusInd', 'RBL', 'Yes', 'Bandhan', 'AU', 'IDFC First']
col = lambda grp, y: 1 + 3 * grp + y          # grp: NII,Trs,PPoP,PBT,PAT,Adv,Dep,Inv,TA,NW,ABV ; y: 0 FY26, 1 FY27, 2 FY28
byname = lambda tab, n: next(r for r in W[tab] if r and r[0] == n)
INP = [byname('Inputs', b) for b in BANKS]
NT = [byname('NIM_Trend', b) for b in BANKS]
TI = [byname('Treasury_Income', b) for b in BANKS]
tr = byname('Treasury_Income', '17 private banks (reporting)')
SC = [byname('Scorecard', b) for b in BANKS]
NS = W['NIM_Sensitivity']


def sens(case, src_=None):
    ns = src_ or NS
    i = next(k for k, r in enumerate(ns) if r and r[0] == case)
    out_ = []
    for r in ns[i + 2:]:
        out_.append(r)
        if str(r[0]).endswith('banks') or str(r[0]).endswith('PSBs'):
            return out_


def bond(src_):
    return {int(r[1]): src_[i + 2:i + (N if src_ is W['Bond_MTM'] else 9) + 3] for i, r in enumerate(src_) if r and r[0] == 'Yield move (bp)'}


BM, PBM = bond(W['Bond_MTM']), bond(PW['Bond_MTM'])
S27, S28 = sens('Base case, FY27E'), sens('Base case, FY28E')
U27, U28 = sens('Upside case, FY27E'), sens('Upside case, FY28E')
X27, X28 = sens('Stress case, FY27E'), sens('Stress case, FY28E')
PS27, PS28, PX28 = (sens(c, PW['NIM_Sensitivity']) for c in ('Base case, FY27E', 'Base case, FY28E', 'Stress case, FY28E'))
PTR = next(r for r in PW['Treasury_Income'] if r and r[0] == '9 PSBs')
PMD = next(r for r in PW['Model_Data'] if r and r[0] == '9 PSBs')
RT = G['rates']
rate = {r[0]: r for r in RT}
LATEST = '2026-10'
mlab = lambda s: dt.date(int(s[:4]), int(s[5:7]), 1).strftime('%b-%y')
BLK = G['blk']
REV = G['rev']
Q = G['Q']
J = list(range(3, 8))                     # Q2FY26..Q2FY27, complete for all 17
QJ = [Q[j] for j in J]
rv = lambda tab, i: REV[tab][KEY[i]]
rsum = lambda tab, j: sum(rv(tab, i)[j] for i in range(N))

ALIAS = {'EPS': ('EPS (Rs', 'EPS (₹)', 'Adj EPS'), 'RoE': ('RoE', 'ROAE', 'ROE (%)'), 'ROAE': ('RoE', 'ROAE'), 'Cost of deposits': ('Cost of deposit',)}


def pfull(k, prefix, section_has=None):
    """FY21..FY28 values of the first ratio-tab row whose label starts with prefix"""
    for pre in ALIAS.get(prefix, (prefix,)):
        for key, v in P[k]['data'].items():
            sec_, lab = key.split('::', 1)
            if re.sub(r'\s+', ' ', lab).lower().startswith(pre.lower()) and (section_has is None or section_has.lower() in sec_.lower()):
                return v
    return [None] * 8


prow = lambda k, p, s=None: pfull(k, p, s)[3:]
FY = ['FY21', 'FY22', 'FY23', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E']
agg = lambda lab: [sum(pfull(k, lab)[y] for k in KEY) / 1000 for y in range(8)]
NII_H, PPOP_H, PROV_H, PAT_H = agg('Net interest income'), agg('Pre- provisioning'), agg('Provision & Contingency'), agg('PAT')
TRS = [TOT[col(1, y)] / 100 for y in range(3)]
for y in range(3):
    assert abs(PAT_H[5 + y] - TOT[col(4, y)] / 100) < 15, ('PAT', y, PAT_H[5 + y], TOT[col(4, y)])

tot27, tot28 = S27[N], S28[N]
b27, b28, x28, u28 = S27[N], S28[N], X28[N], U28[N]
p28, px28 = PS28[9], PX28[9]
CMP = [r[14] for r in INP]
RATED = {'ICICI Bank': ('Outperform', 1795), 'HDFC Bank': ('Outperform', 1012), 'Axis Bank': ('Outperform', 1570), 'Federal Bank': ('BUY', 397),
         'City Union Bank': ('BUY', 260), 'South Indian Bank': ('BUY', 63)}
rating = lambda i: RATED.get(BANKS[i], ('NR', None))[0]
tp = lambda i: RATED.get(BANKS[i], ('NR', None))[1]
upside = lambda i: (tp(i) / CMP[i] - 1) * 100
RANKED = sorted(range(N), key=lambda i: SC[i][16])

adv_g = (rsum('Advances', 7) / rsum('Advances', 3) - 1) * 100
dep_g = (rsum('Deposits', 7) / rsum('Deposits', 3) - 1) * 100
casa = {j: rsum('CASA', j) / rsum('Deposits', j) * 100 for j in J}
cdr = {j: rsum('Advances', j) / rsum('Deposits', j) * 100 for j in J}
npub, npvt = REV['NIM_Public'], REV['NIM_Private']
SY = G['sys'][-13:]
MIXW = sum(INP[i][3] * MD[BANKS[i]][col(5, 1)] for i in range(N)) / TOT[col(5, 1)] * 100
print('adv', adv_g, 'dep', dep_g, 'casa', casa, 'cd', cdr, 'repo', MIXW)

# ================================================================ cover
cov = doc.add_table(rows=1, cols=2)
borders(cov, bottom='single')
cov.autofit = False
a, b = cov.rows[0].cells
a.width, b.width = Cm(8), Cm(CW - 8)
a.paragraphs[0].add_run().add_picture(S + '/logo.png', width=Cm(5.2))
rich(a.add_paragraph(), 'Institutional Research', 13, '8B1E1E', True)
p = b.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, 'Banking Sector', 24, '8B1E1E', True)
p.paragraph_format.space_after = Pt(0)
p = b.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, 'Private Banks NIM and Treasury: a smaller margin gain, a wider gap between banks', 12, '8B1E1E', True)
p = b.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
rich(p, 'Thematic Research Report  |  December 10, 2026', 9.5, bold=True)
fix(cov, [6.5, CW - 6.5])

body = doc.add_table(rows=1, cols=2)
borders(body)
body.autofit = False
side, main = body.rows[0].cells
side.width, main.width = Cm(1.1), Cm(CW - 1.1)
shade(side, 'D9D2C9')
tcpr = side._tc.get_or_add_tcPr()
td = OxmlElement('w:textDirection')
td.set(qn('w:val'), 'btLr')
tcpr.append(td)
va = OxmlElement('w:vAlign')
va.set(qn('w:val'), 'center')
tcpr.append(va)
p = side.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
rich(p, 'Banking Sector Update', 16, bold=True)
main.paragraphs[0].paragraph_format.space_after = Pt(2)
rich(main.paragraphs[0], 'Executive Summary', 12, '8B1E1E', True)


def ex_head(t, text):
    para(f'**{t}**', size=9.5, after=0, keep=True, where=main)
    para(text, size=9.5, after=3, where=main)


ex_head('A new rate-hike cycle has begun', f'The repo rate has moved from 5.25% to 6.00% in two months. Private banks enter this cycle with Q2FY27 advances up {adv_g:.1f}% and deposits up {dep_g:.1f}% year on year, a credit-deposit ratio of {cdr[7]:.1f}% and CASA down to {casa[7]:.1f}% from {casa[3]:.1f}%.')
ex_head('A smaller margin gain than at PSU banks', f'With the December hike and one more 25bp that we assume in February 2027, our base case adds about ₹{bn(b27[4]):.0f}bn to FY27E and ₹{bn(b28[4]):.0f}bn to FY28E net interest income (NII) of 17 private banks. Net interest margin (NIM) improves {b27[5]:.1f}bp and {b28[5]:.1f}bp, and FY28E profit after tax (PAT) {pc(b28[7])}% against {pc(p28[7])}% at PSU banks.')
ex_head('Deposit pricing is the swing factor', f'In our stress case (faster and fuller term-deposit repricing, part pass-through on loans) FY28E NII is about ₹{abs(bn(x28[4])):.0f}bn lower, NIM {x28[5]:.0f}bp and PAT {pc(x28[7])}%. The rate on fresh term deposits at private banks rose to {rate[LATEST][19]:.2f}% in October from {rate["2026-09"][19]:.2f}% in September.')
ex_head('The gap between banks is wide', f'The base-case FY28E NIM effect ranges from {min(S28[i][5] for i in range(N)):+.0f}bp to {max(S28[i][5] for i in range(N)):+.0f}bp. Tamilnad Mercantile, Karnataka, ICICI and Axis gain; AU, IndusInd and DCB lose the most because more loans are fixed-rate or funding leans on term deposits.')
ex_head('Treasury and bond risk matter little', f'Core investment gains of the 15 banks that report them were about ₹{bn(tr[7]):.0f}bn in Q1FY27 and ₹{bn(tr[8]):.0f}bn in Q2FY27. A 50bp rise in yields would cost about ₹{abs(bn(BM[50][N][2])):.0f}bn through profit and loss and ₹{abs(bn(BM[50][N][1])):.0f}bn through the available-for-sale (AFS) reserve.')
ex_head('Earnings', f'We estimate private bank PAT of ₹{PAT_H[6] / 1000:.2f}tn in FY27E and ₹{PAT_H[7] / 1000:.2f}tn in FY28E (₹{PAT_H[5] / 1000:.2f}tn in FY26), led by loan growth and lower credit cost rather than by rate hikes.')
cov_txt = '; '.join(f'**{BANKS[i]}** {rating(i)}, ₹{tp(i):,}' for i in range(N) if tp(i))
ex_head('Our ratings', f'{cov_txt}. The other 11 banks are not rated (NR). On our comparison screen {BANKS[RANKED[0]]}, {BANKS[RANKED[1]]} and {BANKS[RANKED[2]]} rank highest; the screen is not a rating.')
para('**Key estimates: 17 private banks**', size=9, after=1, keep=True, where=main)
rows = [['₹ bn', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E']]
for lab, ser in [('Net interest income', NII_H), ('Pre-provision profit', PPOP_H), ('Provisions', PROV_H), ('Net profit', PAT_H)]:
    rows.append([lab] + [f'{v:,.0f}' for v in ser[3:]])
rows.append(['Treasury gains', 'n.a.', 'n.a.'] + [f'{v:,.0f}' for v in TRS])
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

# ---------------------------------------------------------------- contents + snapshot
newpage()
para('Contents', size=14, color='8B1E1E', bold=True, justify=False)
TOC = ['The investment theme', 'The rate cycle and how it reaches banks', 'Balance sheet: credit, deposits and liquidity', 'Net interest margin: where private banks stand', 'What the rate hikes do to margins',
       'Treasury income and the bond book', 'Earnings, asset quality and capital', 'Valuation and view', 'Workings and assumptions', 'Bank-wise financial summary', 'Disclosures and disclaimer']
table([['Section', 'Page']] + [[t, str(PAGES.get(t, ''))] for t in TOC], [15.2, 3.0], size=10, band=False)
para('')
rows = [['Bank', 'CMP (₹)', 'Rating', 'Target (₹)', 'PAT FY26 (₹bn)', 'PAT FY27E (₹bn)', 'PAT FY28E (₹bn)', 'RoA FY27E (%)', 'RoE FY27E (%)', 'P/ABV FY27E (x)', 'P/ABV FY28E (x)']]
for i, k_ in enumerate(KEY):
    m = MD[BANKS[i]]
    rows.append([BANKS[i], f0(CMP[i]), rating(i), f0(tp(i)) if tp(i) else '-', f0(bn(m[col(4, 0)])), f0(bn(m[col(4, 1)])), f0(bn(m[col(4, 2)])), pc(SC[i][3], 2), pc(SC[i][5]), f2(SC[i][1]), f2(SC[i][2])])
table_ex('Private banks snapshot', 'Company, Sunidhi Research. CMP is the price used in our working of 8 December 2026. Rating and target are from our latest result update on each covered bank; NR = not rated', rows,
         [4.2, 1.3, 1.8, 1.3, 1.35, 1.35, 1.35, 1.35, 1.35, 1.4, 1.45], size=7.5)

# ================================================================ 1 theme
chapter('The investment theme')
para('Private banks led the sector in growth and margins for most of the last cycle. The 2025 rate cuts then pulled loan yields down quickly, while deposit costs followed slowly. The cycle has now turned. The question is no longer whether margins rise at first, but which banks keep the gain once deposits reprice. This report asks four questions.')
bullets(['**How much margin do private banks gain** from the hikes of October and December 2026 and from a further hike?',
         '**How long does the gain last** when loans and deposits are growing above 20% and CASA is slipping?',
         '**How much do treasury income and the bond book matter** for this group?',
         '**Which banks are best placed** after allowing for valuation, core profitability, growth and rate risk?'])
sub('The answer in one table')
table_ex('Private banks against PSU banks on the theme', 'Sunidhi Research. PSU figures are from our PSU banks working on the same method and assumptions',
         [['Item', '17 private banks', '9 PSU banks', 'Our reading'],
          ['NII, base case FY27E', f'+₹{bn(b27[4]):.0f}bn', f'+₹{bn(PS27[9][4]):.0f}bn', 'Positive for both'],
          ['NII, base case FY28E', f'+₹{bn(b28[4]):.0f}bn', f'+₹{bn(p28[4]):.0f}bn', 'Gain narrows in FY28'],
          ['NIM, base case FY28E', f'+{b28[5]:.1f}bp', f'+{p28[5]:.1f}bp', 'Modest'],
          ['PAT, base case FY28E', f'+{pc(b28[7])}%', f'+{pc(p28[7])}%', 'Less for private banks'],
          ['NIM, stress case FY28E', f'{x28[5]:+.1f}bp', f'{px28[5]:+.1f}bp', 'Both turn negative'],
          ['Core treasury gains, Q1 to Q2FY27', f'₹{bn(tr[7]):.0f}bn to ₹{bn(tr[8]):.0f}bn', f'₹{bn(PTR[7]):.0f}bn to ₹{bn(PTR[8]):.0f}bn', 'A PSU problem, not a private one'],
          ['+50bp yields: P&L; AFS reserve', f'₹{abs(bn(BM[50][N][2])):.0f}bn; ₹{abs(bn(BM[50][N][1])):.0f}bn', f'₹{abs(bn(PBM[50][9][2])):.0f}bn; ₹{abs(bn(PBM[50][9][1])):.0f}bn', 'Manageable']],
         [5.4, 3.7, 3.7, 5.4], size=8.5, wrap_left=True)
sub('What is different about private banks in this cycle', [
    f'**Loan book.** About {MIXW:.0f}% of domestic loans of the 17 are linked to the repo rate on a loan-weighted basis, but the range is wide, from {min(r[3] for r in INP) * 100:.0f}% to {max(r[3] for r in INP) * 100:.0f}%. Banks with large fixed-rate retail, vehicle or microfinance books gain little.',
    f'**Funding.** The current and savings account (CASA) ratio of the 17 fell to {casa[7]:.1f}% from {casa[3]:.1f}% in a year. Many private banks pay more for term and bulk money than PSU banks and several raised large foreign currency non-resident (FCNR(B)) deposits.',
    '**Investment book.** Government securities are mostly held to maturity (HTM), and the books are smaller relative to assets than at PSU banks. Treasury gains are a small part of profit for most names.',
    f'**Valuation.** The spread is large, from {min(SC[i][2] for i in range(N)):.1f}x to {max(SC[i][2] for i in range(N)):.1f}x FY28E adjusted book value (ABV), so stock selection matters more than the sector call.'])

# ================================================================ 2 rate cycle
chapter('The rate cycle and how it reaches banks')
repo_ch = {'2018-01': 6.0, '2018-06': 6.25, '2018-08': 6.5, '2019-02': 6.25, '2019-04': 6.0, '2019-06': 5.75, '2019-08': 5.4, '2019-10': 5.15, '2020-03': 4.4, '2020-05': 4.0, '2022-05': 4.4,
           '2022-06': 4.9, '2022-08': 5.4, '2022-09': 5.9, '2022-12': 6.25, '2023-02': 6.5, '2025-02': 6.25, '2025-04': 6.0, '2025-06': 5.5, '2025-12': 5.25, '2026-10': 5.5, '2026-12': 6.0}
months = [r[0] for r in RT if r[2] is not None]
repo, cur = [], 6.0
for mth in months:
    cur = repo_ch.get(mth, cur)
    repo.append(cur)
sub('From easing to tightening', [
    'The policy repo rate was cut from 6.50% to 5.25% during 2025. It was raised to 5.50% in October 2026 and to 6.00% on 4 December 2026. Our models are taken to include the October hike but not the December one.',
    'The last full cycle is a useful guide. Between April 2022 and early 2023 the repo rate rose 250bp. Lending rates moved first and deposit rates caught up over the following year.'])
c1 = chart_ex('Repo rate and private bank lending and term-deposit rates since 2018 (%)', 'RBI, Sunidhi Research', ['Month', 'Repo rate', 'Private lending rate, outstanding', 'Private term deposit rate, outstanding'],
              [[mlab(m), repo[i], rate[m][2], rate[m][13]] for i, m in enumerate(months)],
              lines([mlab(m) for m in months], [repo, [rate[m][2] for m in months], [rate[m][13] for m in months]], ['Repo rate', 'Lending rate (outstanding)', 'Term deposit rate (outstanding)'], step=6),
              xchart=('line', [1, 2, 3]))
place(c1)
pts = ['2022-04', '2023-03', '2024-03']
chg = lambda i, a_, b_: (rate[b_][i] - rate[a_][i]) * 100
rows = [['Rate (%)', 'Apr-22', 'Mar-23', 'Mar-24', 'Change in year 1 (bp)', 'Change in year 2 (bp)']]
for lab, i in [('Private lending rate, outstanding', 2), ('PSB lending rate, outstanding', 1), ('Private term deposit rate, outstanding', 13), ('PSB term deposit rate, outstanding', 12)]:
    rows.append([lab] + [f2(rate[p_][i]) for p_ in pts] + [f'{chg(i, pts[0], pts[1]):+.0f}', f'{chg(i, pts[1], pts[2]):+.0f}'])
table_ex('Transmission in the 2022-24 cycle', 'RBI, Sunidhi Research', rows, [7, 1.8, 1.8, 1.8, 2.9, 2.9], size=8)
para(f'In the first year of that cycle private bank lending rates rose {chg(2, pts[0], pts[1]):.0f}bp and outstanding term-deposit rates {chg(13, pts[0], pts[1]):.0f}bp. In the second year lending rates changed by {chg(2, pts[1], pts[2]):+.0f}bp while deposit rates added {chg(13, pts[1], pts[2]):.0f}bp. **The margin gain came early and was then given back.** We expect the same order this time.')
sub('Where rates stand today', [
    f'In October 2026 the weighted average lending rate on outstanding rupee loans was {rate[LATEST][2]:.2f}% at private banks and {rate[LATEST][1]:.2f}% at PSU banks. The October hike has started to lift both.',
    f'On fresh loans private banks charged {rate[LATEST][8]:.2f}% against {rate[LATEST][7]:.2f}% at PSU banks, a gap of {(rate[LATEST][8] - rate[LATEST][7]) * 100:.0f}bp.',
    f'Deposit pricing has turned. The rate on fresh term deposits at private banks was {rate[LATEST][19]:.2f}% in October against {rate["2026-09"][19]:.2f}% in September, and is still {abs(rate[LATEST][22]) * 100:.0f}bp below PSU banks. This is the number to watch.'])


def pairchart(title, key):
    d = BLK[key]
    return chart_ex(title, 'RBI, Sunidhi Research', ['Month', 'Public sector banks', 'Private sector banks', 'Spread'], [[mlab(r[0])] + r[1:] for r in d],
                    lines([mlab(r[0]) for r in d], [[r[1] for r in d], [r[2] for r in d]], ['Public', 'Private']), full=False, xchart=('line', [1, 2]))


place(pairchart('Lending rate, outstanding rupee loans (%)', 'os'), pairchart('Lending rate, fresh rupee loans (%)', 'fresh'))
place(pairchart('Term deposit rate, outstanding (%)', 'tdos'), pairchart('Term deposit rate, fresh (%)', 'tdfresh'))


def mclr(title, key):
    d = BLK[key]
    return chart_ex(title, 'RBI, Sunidhi Research', ['Month', 'Minimum', 'Maximum', 'Median'], [[mlab(r[0])] + r[1:] for r in d],
                    lines([mlab(r[0]) for r in d], [[r[3] for r in d], [r[2] for r in d], [r[1] for r in d]], ['Median', 'Maximum', 'Minimum'], label_ends=False), full=False, xchart=('line', [1, 2, 3]))


place(mclr('One-year MCLR: private sector banks (%)', 'mclr_pvt'), mclr('One-year MCLR: public sector banks (%)', 'mclr_psb'))
MR = G['mclr_rows']
hi = next(i for i, r in enumerate(MR) if r and str(r[0]).startswith('Public Sec'))
hdr = MR[hi]
dcols = [j for j, v in enumerate(hdr) if re.match(r'20\d\d-', str(v))]
cols = [dcols[0]] + dcols[-6:]
rows = [['Bank'] + [mlab(str(hdr[j])[:7]) for j in cols]]
pi_ = next(i for i, r in enumerate(MR) if r and str(r[0]).startswith('Private Sec'))
for r in MR[pi_ + 1:]:
    if not r or r[0] is None or str(r[0]).startswith(('Foreign', 'Small')):
        break
    if all(isinstance(r[j], (int, float)) for j in cols):
        rows.append([str(r[0]).strip()] + [f2(r[j]) for j in cols])
table_ex('Private sector banks: one-year marginal cost of funds based lending rate, MCLR (%)', 'RBI, Sunidhi Research', rows, [5.4] + [1.8] * 7, size=7.5)
para('MCLR-linked loans pick up a higher rate only at their reset date. MCLR is a small part of most private bank books, so it matters less here than at PSU banks.')
BE = G['bench']
c = chart_ex('Private bank floating-rate rupee loans by benchmark (% share)', 'RBI, Sunidhi Research', ['Quarter', 'External benchmark', 'MCLR'], [[mlab(r[0]), r[4], r[5]] for r in BE],
             bars([mlab(r[0]) for r in BE], [[r[4] for r in BE], [r[5] for r in BE]], ['External benchmark (EBLR)', 'MCLR'], stacked=True), full=False, xchart=('bar', [1, 2]), stacked=True)
c2 = chart_ex('External-benchmark share of floating loans (%)', 'RBI, Sunidhi Research', ['Quarter', 'Public', 'Private'], [[mlab(r[0]), r[1], r[4]] for r in BE],
              lines([mlab(r[0]) for r in BE], [[r[1] for r in BE], [r[4] for r in BE]], ['Public', 'Private'], fmt='{:.0f}'), full=False, xchart=('line', [1, 2]))
place(c, c2)
para(f'About {BE[-1][4]:.0f}% of floating-rate loans at private banks are on an external benchmark, against {BE[-1][1]:.0f}% at PSU banks. **Floating loans at private banks reprice almost at once.** The shares above exclude fixed-rate loans, which are large at several banks and explain why the repo-linked share of total loans is much lower.')
sr = openpyxl.load_workbook('D:/AI Work/Banking Industry Data/1 Master Workbooks/Banks MCLR (new).xlsx', data_only=True, read_only=True)['Sector Rates']
sr = [list(r) for r in sr.iter_rows(values_only=True)]
blocks, cur = {}, None
for r in sr:
    if r and isinstance(r[0], str) and r[0].startswith(('Outstanding', 'Fresh')):
        cur = r[0].split()[0]
        blocks[cur] = {}
    elif cur and r and isinstance(r[0], str) and isinstance(r[1], (int, float)):
        blocks[cur][r[0]] = r[1:4]
rows = [['Sector', 'Outstanding rate (%)', '1-year change (bp)', 'Fresh rate (%)', '1-year change (bp)']]
for k_, v in blocks['Outstanding'].items():
    fr = blocks['Fresh'].get(k_, [None, None, None])
    rows.append([k_, f2(v[0]), f'{float(v[2]):+.0f}', f2(fr[0]), f'{float(fr[2]):+.0f}' if fr[2] is not None else 'n.a.'])
table_ex('Sector-wise lending rates of scheduled commercial banks, October 2026', 'RBI, Sunidhi Research', rows, [6.2, 3, 3, 3, 3], size=8)

# ================================================================ 3 balance sheet
chapter('Balance sheet: credit, deposits and liquidity')
sub('Credit is running ahead of deposits', [
    f'Bank credit of the scheduled commercial banks stood at ₹{SY[-1][1] / 1000:.1f}tn at end-October 2026, up {SY[-1][2] * 100:.1f}% year on year, against deposit growth of {SY[-1][4] * 100:.1f}% (₹{SY[-1][3] / 1000:.1f}tn). The system credit-deposit ratio was {SY[-1][5] * 100:.1f}% against {SY[0][5] * 100:.1f}% a year earlier. This gap is why we do not expect deposit rates to stay still.'])
a = chart_ex('System credit and deposit growth (% yoy)', 'RBI, Sunidhi Research', ['Month', 'Credit growth', 'Deposit growth'], [[mlab(r[0]), r[2] * 100, r[4] * 100] for r in SY],
             lines([mlab(r[0]) for r in SY], [[r[2] * 100 for r in SY], [r[4] * 100 for r in SY]], ['Credit', 'Deposits'], fmt='{:.1f}'), full=False, xchart=('line', [1, 2]))
b = chart_ex('System credit-deposit ratio (%)', 'RBI, Sunidhi Research', ['Month', 'CD ratio'], [[mlab(r[0]), r[5] * 100] for r in SY],
             lines([mlab(r[0]) for r in SY], [[r[5] * 100 for r in SY]], ['Credit-deposit ratio'], fmt='{:.1f}'), full=False, xchart=('line', [1]))
place(a, b)
gs = openpyxl.load_workbook('D:/AI Work/Banking Industry Data/1 Master Workbooks/Gross Bank Credit by Major Sectors (new).xlsx', data_only=True, read_only=True)['Summary']
gs = [list(r) for r in gs.iter_rows(values_only=True)]
hdr = gs[2]
gl = {}
for r in gs:
    if r and isinstance(r[0], str) and isinstance(r[-1], (int, float)):
        gl.setdefault(r[0].strip(), r[1:14])
pick = lambda p_: next(v for k_, v in gl.items() if k_.startswith(p_))
mj = [('Agriculture', pick('Agriculture & Allied')), ('Industry', pick('Industry (Micro')), ('Services', pick('Services')), ('Personal loans', pick('Personal Loans'))]
short13 = [re.sub(r'(\w{3})\w*\.? \d+, 20(\d\d)', r'\1-\2', str(x)) for x in hdr[1:14]]
a = chart_ex('Credit growth by major sector (% yoy)', 'RBI, Sunidhi Research', ['Month'] + [n for n, _ in mj], [[short13[i]] + [v[i] * 100 for _, v in mj] for i in range(13)],
             lines(short13, [[v[i] * 100 for i in range(13)] for _, v in mj], [n for n, _ in mj], label_ends=False), full=False, xchart=('line', [1, 2, 3, 4]))
segs = [('Gold loans', 'Loans against gold'), ('NBFCs', 'Non-Banking Financial'), ('MSME (micro, small)', 'Micro & Small'), ('Commercial real estate', 'Commercial Real Estate'), ('Large industry', 'Large'), ('Vehicle', 'Vehicle Loans'), ('Infrastructure', 'Infrastructure'), ('Housing', 'Housing (Incl'), ('Credit card', 'Credit Card')]
vals = [(n, pick(p_)[-1] * 100) for n, p_ in segs]
b = chart_ex('Credit growth by segment, October 2026 (% yoy)', 'RBI, Sunidhi Research', ['Segment', 'Growth'], [[n, v] for n, v in vals],
             bars([n for n, _ in vals], [[v for _, v in vals]], [''], fmt='{:.0f}', rot=45), full=False, xchart=('bar', [1]))
place(a, b)
para('Growth is broad. Industry and services are now growing faster than personal loans, helped by lending to non-banking finance companies (NBFCs), small businesses and gold loans. Private banks are well placed in small business, NBFC and gold lending; slower housing and card growth matters more to the large retail lenders.')
sub('Private banks: growing above the system', [
    f'Gross advances of the 17 banks grew {adv_g:.1f}% year on year to ₹{rsum("Advances", 7) / 1e6:.1f}tn in Q2FY27, while deposits grew {dep_g:.1f}% to ₹{rsum("Deposits", 7) / 1e6:.1f}tn. Their CASA ratio fell to {casa[7]:.1f}% from {casa[3]:.1f}% and the credit-deposit ratio was {cdr[7]:.1f}%. Part of the deposit growth in Q2FY27 came from FCNR(B) money raised through the swap window.'])
a = chart_ex('17 private banks: advances and deposits (₹ tn)', 'Company, Sunidhi Research', ['Quarter', 'Advances', 'Deposits'], [[Q[j], rsum('Advances', j) / 1e6, rsum('Deposits', j) / 1e6] for j in J],
             bars(QJ, [[rsum('Advances', j) / 1e6 for j in J], [rsum('Deposits', j) / 1e6 for j in J]], ['Advances', 'Deposits'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0.0')
b = chart_ex('17 private banks: CASA and credit-deposit ratio (%)', 'Company, Sunidhi Research', ['Quarter', 'CASA ratio', 'CD ratio'], [[Q[j], casa[j], cdr[j]] for j in J],
             lines(QJ, [[cdr[j] for j in J], [casa[j] for j in J]], ['Credit-deposit ratio', 'CASA ratio'], fmt='{:.1f}'), full=False, xchart=('line', [1, 2]), fmt='0.0')
place(a, b)
yoy = lambda tab, i: (rv(tab, i)[7] / rv(tab, i)[3] - 1) * 100
place(chart_ex('Loan and deposit growth by bank, Q2FY27 (% yoy)', 'Company, Sunidhi Research', ['Bank', 'Advances', 'Deposits'], [[SHORT[i], yoy('Advances', i), yoy('Deposits', i)] for i in range(N)],
               bars(SHORT, [[yoy('Advances', i) for i in range(N)], [yoy('Deposits', i) for i in range(N)]], ['Advances', 'Deposits'], fmt='{:.0f}'), xchart=('bar', [1, 2]), fmt='0.0'))
ratio = lambda i, j: rv('CASA', i)[j] / rv('Deposits', i)[j] * 100
place(chart_ex('CASA ratio by bank (%)', 'Company, Sunidhi Research. Computed on total deposits', ['Bank', 'Q2FY26', 'Q2FY27'], [[SHORT[i], ratio(i, 3), ratio(i, 7)] for i in range(N)],
               bars(SHORT, [[ratio(i, 3) for i in range(N)], [ratio(i, 7) for i in range(N)]], ['Q2FY26', 'Q2FY27'], fmt='{:.0f}'), xchart=('bar', [1, 2]), fmt='0.0'))
hi_c = sorted(range(N), key=lambda i: -ratio(i, 7))[:3]
lo_c = sorted(range(N), key=lambda i: ratio(i, 7))[:3]
para(f'{", ".join(BANKS[i] for i in hi_c)} have the highest CASA ratios and the most protection when deposit rates rise. {", ".join(BANKS[i] for i in lo_c)} depend more on term and bulk money. FCNR(B) deposits are fixed-rate and do not reprice with the repo, which helps the large raisers in the first year.')

# ================================================================ 4 NIM
chapter('Net interest margin: where private banks stand')
sub('The decline has not fully stopped', [
    f'The simple average NIM of the private banks in our quarterly review fell from {dict(npvt)["Q1FY25"]:.2f}% in Q1FY25 to {dict(npvt)["Q2FY26"]:.2f}% in Q2FY26, recovered to {dict(npvt)["Q4FY26"]:.2f}% in Q4FY26 and slipped again to {npvt[-1][1]:.2f}% in Q2FY27, with FCNR(B) inflows a main reason. PSU banks are lower at {npub[-1][1]:.2f}% but have been steadier.'])
d1 = npvt[-12:]
d2 = dict((q, v) for q, v in npub)
d1 = [(q, v) for q, v in d1 if q in d2]
place(chart_ex('Average NIM: private and public banks (%)', 'Company, Sunidhi Research. Simple average of banks as tracked in our quarterly review (15 private banks, without IndusInd and Yes)', ['Quarter', 'Private', 'Public'], [[q, v, d2[q]] for q, v in d1],
               lines([q for q, _ in d1], [[v for _, v in d1], [d2[q] for q, _ in d1]], ['Private sector banks', 'Public sector banks']), xchart=('line', [1, 2])))
rows = [['Bank', 'NIM Q2FY26', 'NIM Q1FY27', 'NIM Q2FY27', 'QoQ (bp)', 'Loan yield Q2FY27', 'Deposit cost Q2FY27', 'Yield less cost']]
for r in NT:
    rows.append([r[0] + (' *' if r[18] else ''), f2(r[1]), f2(r[2]), f2(r[3]), sg(r[4], 0), f2(r[8]), f2(r[13]), f2(r[16])])
table_ex('Margin, loan yield and deposit cost by bank (%)', 'Company, Sunidhi Research. * Basis differs: loan yield is our computation and/or the cost shown is cost of funds (HDFC margin on interest-earning assets)', rows, [4.6, 1.8, 1.8, 1.8, 1.6, 2.2, 2.2, 2.0], size=8)
place(chart_ex('Loan yield: Q2FY26 against Q2FY27 (%)', 'Company, Sunidhi Research', ['Bank', 'Q2FY26', 'Q2FY27'], [[SHORT[i], NT[i][6], NT[i][8]] for i in range(N)],
               bars(SHORT, [[NT[i][6] for i in range(N)], [NT[i][8] for i in range(N)]], ['Q2FY26', 'Q2FY27'], fmt='{:.1f}'), xchart=('bar', [1, 2])))
place(chart_ex('Cost of deposits or funds: Q2FY26 against Q2FY27 (%)', 'Company, Sunidhi Research', ['Bank', 'Q2FY26', 'Q2FY27'], [[SHORT[i], NT[i][11], NT[i][13]] for i in range(N)],
               bars(SHORT, [[NT[i][11] for i in range(N)], [NT[i][13] for i in range(N)]], ['Q2FY26', 'Q2FY27'], fmt='{:.1f}'), xchart=('bar', [1, 2])))
table_ex('What managements say on margins', 'Company earnings calls, Q2FY27, Sunidhi Research', [['Bank', 'Management view']] + [[r[0], r[17]] for r in NT], [5.0, 13.2], size=8.5, wrap_left=True)
sub('Reading the quarter', [
    f'Margins fell sequentially at {sum(r[4] < 0 for r in NT)} of the 17 banks in Q2FY27, with the sharpest falls at IDFC First, IndusInd, Kotak and ICICI; RBL, South Indian and City Union improved. Over the year loan yields fell at most banks as the 2025 cuts passed through, and deposit costs fell as well but usually by less.',
    'Most managements call Q2 or Q3 the bottom and expect improvement from Q4 as the October hike reaches loan books.'])

# ================================================================ 5 sensitivity
chapter('What the rate hikes do to margins')
sub('How the money moves', [
    'A repo hike works through four channels, in this order: repo-linked and other external-benchmark loans reset almost at once; borrowings reprice within months; MCLR loans reset over the following year; and term deposits reprice as they mature. The NII effect in any year is the extra interest on loans less the extra cost of deposits and borrowings. The full method is set out in the section on workings and assumptions.'])
sc_rows = [['Scenario', 'What it assumes'],
           ['Upside', 'Hikes of 50bp (December) and 50bp (February). Slow deposit repricing: 50% of term deposits by FY28, 60% pass-through of the repo move, no extra competitive cost.'],
           ['Base', 'Hikes of 50bp and 25bp. 60% of term deposits reprice by FY28, 80% pass-through, 15bp of extra cost from competition for deposits.'],
           ['Stress', 'Hikes of 50bp and 25bp. 70% of term deposits reprice by FY28, 90% pass-through, 25bp of competitive cost, 85% pass-through to repo loans and slower MCLR repricing.']]
table_ex('Three scenarios', 'Sunidhi Research. The same as in our PSU banks work, so the two can be compared', sc_rows, [2.4, 15.8], size=8.5, wrap_left=True)
rows = [['Bank', 'NII FY27E (₹bn)', 'NII FY28E (₹bn)', 'NIM FY27E (bp)', 'NIM FY28E (bp)', 'PAT FY27E (%)', 'PAT FY28E (%)', 'RoA FY28E (bp)']]
for i in range(N + 1):
    x, y = S27[i], S28[i]
    rows.append([x[0], sg(bn(x[4]), 1), sg(bn(y[4]), 1), sg(x[5]), sg(y[5]), sg(x[7] * 100), sg(y[7] * 100), sg(y[8])])
table_ex('Base case: change against our current estimates', 'Sunidhi Research', rows, [5.0] + [1.88] * 7, size=8, bold_rows=(N + 1,))
place(chart_ex('NIM effect in FY28E by scenario (bp)', 'Sunidhi Research', ['Bank', 'Upside', 'Base', 'Stress'], [[SHORT[i], U28[i][5], S28[i][5], X28[i][5]] for i in range(N)],
               bars(SHORT, [[U28[i][5] for i in range(N)], [S28[i][5] for i in range(N)], [X28[i][5] for i in range(N)]], ['Upside', 'Base', 'Stress'], fmt='{:.0f}'), xchart=('bar', [1, 2, 3]), fmt='0.0'))
rows = [['Case', 'NII (₹bn)', 'NIM (bp)', 'PAT (₹bn)', 'PAT (%)']]
for nm, blk_ in [('Upside FY27E', U27), ('Upside FY28E', U28), ('Base FY27E', S27), ('Base FY28E', S28), ('Stress FY27E', X27), ('Stress FY28E', X28)]:
    t = blk_[N]
    rows.append([nm, sg(bn(t[4]), 0), sg(t[5]), sg(bn(t[6]), 0), sg(t[7] * 100)])
table_ex('17 private banks: all scenarios', 'Sunidhi Research', rows, [6, 3, 3, 3, 3], size=8.5)
neg = [BANKS[i] for i in range(N) if S28[i][4] < 0]
sub('Reading the results', [
    f'In the base case the gain is positive for all 17 banks in FY27E. In FY28E it turns negative at {len(neg)}: {", ".join(neg)}. These have more fixed-rate loans or a heavier reliance on term deposits.',
    f'The upside case is much larger in FY28E ({u28[5]:+.1f}bp) because further hikes keep loan yields rising while deposits lag. The stress case turns the sign: {x28[5]:+.1f}bp, or PAT {x28[7] * 100:+.1f}%. **The size of the hikes matters less than how fully banks have to pass them to depositors.**'])
grid_i = next(i for i, r in enumerate(NS) if r and str(r[0]).startswith('Total hike'))
gr = NS[grid_i:grid_i + 5]
rows = [['Total further hikes / term-deposit pass-through'] + [f'{x * 100:.0f}%' for x in gr[0][1:6]]] + [[f'{r[0]:.0f}bp'] + [sg(v) for v in r[1:6]] for r in gr[1:]]
table_ex('FY28E NIM effect (bp): size of hikes against deposit pass-through', 'Sunidhi Research', rows, [7, 2.2, 2.2, 2.2, 2.2, 2.2], size=8.5)
cal_i = next(i for i, r in enumerate(NS) if r and str(r[0]).startswith('Calibration'))
cal = NS[cal_i + 2:cal_i + 2 + N]
rows = [['Bank', 'Our estimate (bp)', 'Management indication (bp)']] + [[r[0], f1(r[1]), 'not given' if isinstance(r[2], str) else f1(r[2])] for r in cal]
table_ex('First-quarter NIM effect of a 25bp hike', 'Company earnings calls, Sunidhi Research', rows, [8, 4, 5], size=8)
para('Few private banks have put a number on the first-quarter effect, so this part of the work cannot be tested against managements as well as at PSU banks. Where one has (Yes Bank), our figure is close to it.')

# ================================================================ 6 treasury
chapter('Treasury income and the bond book')
sub('A small part of the story', [
    f'The 17 banks booked about ₹{TRS[0]:.0f}bn of investment gains in FY26, of which ₹{bn(MD["HDFC Bank"][col(1, 0)]):.0f}bn was at HDFC Bank and included a one-time gain from the HDB Financial Services share sale. Our estimates carry ₹{TRS[1]:.0f}bn for FY27E and ₹{TRS[2]:.0f}bn for FY28E, a small share of pre-provision profit of ₹{PPOP_H[6] / 1000:.2f}tn and ₹{PPOP_H[7] / 1000:.2f}tn.'])
a = chart_ex('Treasury gains of 17 private banks (₹ bn)', 'Company, Sunidhi Research', ['Year', 'Treasury gains'], [[y, TRS[i]] for i, y in enumerate(['FY26', 'FY27E', 'FY28E'])],
             bars(['FY26', 'FY27E', 'FY28E'], [TRS], [''], fmt='{:.0f}'), full=False, xchart=('bar', [1]), fmt='0')
qq = ['Q2FY26', 'Q1FY27', 'Q2FY27']
b = chart_ex('Quarterly investment gains, 15 banks: reported and core (₹ bn)', 'Company, Sunidhi Research', ['Quarter', 'Reported', 'Core'], [[qq[j], bn(tr[1 + j]), bn(tr[6 + j])] for j in range(3)],
             bars(qq, [[bn(tr[1 + j]) for j in range(3)], [bn(tr[6 + j]) for j in range(3)]], ['Reported', 'Core'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0')
place(a, b)
rep = [i for i in range(N) if isinstance(TI[i][8], (int, float))]
q1v = lambda i: bn(TI[i][7]) if isinstance(TI[i][7], (int, float)) else None
place(chart_ex('Core investment gains by bank (₹ bn)', 'Company, Sunidhi Research. Banks that report the figure', ['Bank', 'Q1FY27', 'Q2FY27'], [[SHORT[i], q1v(i), bn(TI[i][8])] for i in rep],
               bars([SHORT[i] for i in rep], [[q1v(i) for i in rep], [bn(TI[i][8]) for i in rep]], ['Q1FY27', 'Q2FY27'], fmt='{:.1f}'), xchart=('bar', [1, 2]), fmt='0.00'))
num_ = lambda v: f1(bn(v)) if isinstance(v, (int, float)) else 'n.a.'
rows = [['Bank (₹ bn)', 'Q2FY26 core', 'Q1FY27 core', 'Q2FY27 core', 'H1FY27 core', 'Model FY27E', 'H2 implied by model', 'PAT at risk: H2 only = H1', '% of FY27E PAT']]
for t in TI + [tr]:
    rows.append([t[0].replace(' (reporting)', ''), num_(t[6]), num_(t[7]), num_(t[8]), num_(t[11]), num_(t[12]), num_(t[13]), num_(t[15]), pc(t[16]) if isinstance(t[16], (int, float)) else 'n.a.'])
table_ex('Treasury gains and what is at risk', 'Company, Sunidhi Research. The total covers the banks that report the figure (FY27E total includes all 17)', rows, [4.4] + [1.72] * 8, size=7.5, bold_rows=(N + 1,))
para(f'If second-half gains only match the first half, about ₹{bn(tr[15]):.0f}bn, or {pc(tr[16])}% of FY27E PAT, is at risk. **Unlike at PSU banks, treasury is not a swing factor for private bank earnings.** The exceptions to watch are banks where gains are a larger part of pre-provision profit, such as IndusInd and Yes Bank.')
sub('The bond book', [
    'The 10-year government bond yield was 7.18% at end-September 2026 against 6.58% a year earlier. Securities in AFS pass mark-to-market changes to a reserve in net worth, those at fair value through profit and loss (FVTPL) to the profit and loss account, and HTM securities are not marked. Only Axis, Karur Vysya, City Union, Karnataka, AU and IDFC First disclose enough of the split or the duration for us to use; for the others both are our assumption.'])
rows = [['Bank', 'HTM (₹bn)', 'AFS (₹bn)', 'FVTPL (₹bn)', 'HTM share (%)', 'Duration AFS', 'Duration FVTPL', 'Duration HTM']]
for r in INP:
    tot_ = r[8] + r[9] + r[10]
    rows.append([r[0], f0(bn(r[8])), f0(bn(r[9])), f0(bn(r[10])), pc(r[8] / tot_, 0), f2(r[11]), f2(r[12]), f2(r[13])])
table_ex('Investment book and modified duration', 'Company, Sunidhi Research. Several books and most durations are our assumption (see workings)', rows, [4.6] + [1.94] * 7, size=8)
place(chart_ex('+50bp in yields: marked loss by bank (₹ bn)', 'Sunidhi Research', ['Bank', 'AFS (reserve)', 'FVTPL (P&L)'], [[SHORT[i], -bn(BM[50][i][1]), -bn(BM[50][i][2])] for i in range(N)],
               bars(SHORT, [[-bn(BM[50][i][1]) for i in range(N)], [-bn(BM[50][i][2]) for i in range(N)]], ['AFS (reserve)', 'FVTPL (P&L)'], fmt='{:.0f}'), xchart=('bar', [1, 2]), fmt='0.0'))
place(chart_ex('+50bp in yields: after-tax loss, % of net worth', 'Sunidhi Research', ['Bank', 'AFS', 'HTM (not booked)'], [[SHORT[i], -BM[50][i][6] * 100, -BM[50][i][7] * 100] for i in range(N)],
               bars(SHORT, [[-BM[50][i][6] * 100 for i in range(N)], [-BM[50][i][7] * 100 for i in range(N)]], ['AFS', 'HTM (not booked)'], fmt='{:.1f}'), xchart=('bar', [1, 2]), fmt='0.00'))
rows = [['Yield move', 'AFS to reserve (₹bn)', 'FVTPL to P&L (₹bn)', 'HTM economic (₹bn)', 'FVTPL, % of FY27E PBT', 'AFS after tax, % of net worth', 'HTM after tax, % of net worth']]
for mv in (-25, 25, 50, 75):
    t = BM[mv][N]
    rows.append([f'{mv:+d}bp', sg(bn(t[1]), 0), sg(bn(t[2]), 0), sg(bn(t[3]), 0), sg(t[5] * 100), sg(t[6] * 100), sg(t[7] * 100)])
table_ex('17 private banks: bond-yield sensitivity', 'Sunidhi Research', rows, [2.6] + [2.6] * 6, size=8.5)
sub('Expected credit loss transition', [
    'The move to expected credit loss (ECL) provisioning from 1 April 2027 includes a one-time fair valuation of the HTM book. We have not computed the amount, which will depend on yields on that date and on the transition rules. A high yield at March 2027 would raise the mark for the sector.'])

# ================================================================ 7 earnings, AQ, capital
chapter('Earnings, asset quality and capital')
sub('Profit growth picks up', [
    f'PAT of the 17 banks rose from ₹{PAT_H[0]:.0f}bn in FY21 to ₹{PAT_H[5] / 1000:.2f}tn in FY26. We estimate ₹{PAT_H[6] / 1000:.2f}tn in FY27E (+{(PAT_H[6] / PAT_H[5] - 1) * 100:.0f}%) and ₹{PAT_H[7] / 1000:.2f}tn in FY28E (+{(PAT_H[7] / PAT_H[6] - 1) * 100:.0f}%), before the rate effect of the December hike. NII growth and lower credit cost at IndusInd, RBL, Bandhan and IDFC First drive much of the rise. HDFC Bank figures include HDFC Ltd from FY24.'])


def yrchart(title, series):
    return chart_ex(title, 'Company, Sunidhi Research', ['Year', 'Value'], [[y, series[i]] for i, y in enumerate(FY)], bars(FY, [series], [''], fmt='{:.0f}'), full=False, xchart=('bar', [1]), fmt='0')


place(yrchart('Net interest income (₹ bn)', NII_H), yrchart('Pre-provision profit (₹ bn)', PPOP_H))
place(yrchart('Provisions and contingencies (₹ bn)', PROV_H), yrchart('Profit after tax (₹ bn)', PAT_H))


def aq(prefix, i, y, sec_=None):
    v = prow(KEY[i], prefix, sec_)[y]
    return None if v is None or v == 0 else v * 100


def aqchart(title, prefix, fmt='{:.1f}'):
    return chart_ex(title, 'Company, Sunidhi Research', ['Bank', 'FY26', 'FY28E'], [[SHORT[i], aq(prefix, i, 2), aq(prefix, i, 4)] for i in range(N)],
                    bars(SHORT, [[aq(prefix, i, 2) for i in range(N)], [aq(prefix, i, 4) for i in range(N)]], ['FY26', 'FY28E'], fmt=fmt), xchart=('bar', [1, 2]), fmt='0.00')


for t_, p_, f_ in [('Gross NPA ratio (%)', 'GNPA', '{:.1f}'), ('Net NPA ratio (%)', 'NNPA', '{:.1f}'), ('Provision coverage ratio (%)', 'PCR', '{:.0f}'), ('Credit cost (%)', 'Credit Costs', '{:.1f}'),
                   ('Return on average assets (%)', 'ROAA', '{:.1f}'), ('Return on equity (%)', 'RoE', '{:.0f}')]:
    place(aqchart(t_, p_, f_))
place(chart_ex('Capital adequacy and CET-1, Q2FY27 (%)', 'Company, Sunidhi Research', ['Bank', 'CRAR', 'CET-1'], [[SHORT[i], rv('CAR', i)[7], rv('CET 1', i)[7]] for i in range(N)],
               bars(SHORT, [[rv('CAR', i)[7] for i in range(N)], [rv('CET 1', i)[7] for i in range(N)]], ['CRAR', 'CET-1'], fmt='{:.0f}'), xchart=('bar', [1, 2]), fmt='0.00'))
sub('Asset quality and capital', [
    'Gross and net non-performing asset (NPA) ratios are low at most banks and provision coverage is comfortable. The areas to watch are microfinance and unsecured retail (Bandhan, IDFC First, RBL, IndusInd, AU), small-business loans and the fast growth in gold loans.',
    f'Capital is strong, with capital adequacy (CRAR) between {min(rv("CAR", i)[7] for i in range(N)):.1f}% and {max(rv("CAR", i)[7] for i in range(N)):.1f}% in Q2FY27. A 50bp rise in yields would reduce net worth by less than 1% at every bank through the AFS reserve. Yes Bank figures are as reported and do not include the effect of the Supreme Court ruling on its AT1 bonds, which on a pro forma basis would take CET-1 to about 11.4%.'])

# ================================================================ 8 valuation
chapter('Valuation and view')


def scatter(ax):
    for i in range(N):
        x, y = prow(KEY[i], 'RoE')[4] * 100, SC[i][2]
        ax.scatter(x, y, color=RED, s=24)
        ax.annotate(SHORT[i], (x, y), fontsize=6.5, xytext=(3, 2), textcoords='offset points')
    ax.set_xlabel('RoE FY28E (%)')
    ax.set_ylabel('P/ABV FY28E (x)')


place(chart_ex('P/ABV against return on equity, FY28E', 'Company, Sunidhi Research', ['Bank', 'RoE FY28E (%)', 'P/ABV FY28E (x)'], [[SHORT[i], prow(KEY[i], 'RoE')[4] * 100, SC[i][2]] for i in range(N)], scatter))
rows = [['Bank', 'P/ABV FY28E (x)', 'Core RoA FY27E (%)', 'Loan CAGR FY26-28E (%)', 'Base rate effect on FY28E PAT (%)', '+50bp loss, % of net worth', 'Weighted score', 'Screen rank']]
for i in RANKED:
    r = SC[i]
    rows.append([r[0], f2(r[2]), pc(r[4], 2), pc(r[6]), sg(r[7] * 100), pc(r[9]), f1(r[15]), str(r[16])])
table_ex('Comparison screen', 'Sunidhi Research. Weights: valuation 30, core RoA 30, loan growth 20, rate benefit 10, bond risk 10. Standalone P/ABV, no value for subsidiaries', rows, [4.6] + [1.94] * 7, size=8)
rows = [['Bank', 'Rating', 'CMP (₹)', 'Target (₹)', 'Upside (%)', 'P/ABV FY28E (x)', 'Screen rank']]
for i in range(N):
    if tp(i):
        rows.append([BANKS[i], rating(i), f0(CMP[i]), f0(tp(i)), f'{upside(i):.0f}', f2(SC[i][2]), str(SC[i][16])])
table_ex('Covered banks: rating and target price', 'Sunidhi Research. Ratings and targets are from the latest result update; upside is on the 8 December 2026 price', rows, [4.6] + [2.2] * 6, size=8.5)
sub('Our view', [
    'The rate cycle alone is not a reason to own the private bank group: the base-case profit gain is small and deposit pricing can reverse it. We prefer banks with a strong deposit franchise, a high repo-linked share and room for credit cost to stay low. The targets above are those of our latest result updates; this report does not change them.',
    f'**ICICI Bank and Axis Bank** carry the largest base-case NIM gain among the large banks ({S28[0][5]:+.1f}bp and {S28[2][5]:+.1f}bp in FY28E). **HDFC Bank** gains too ({S28[1][5]:+.1f}bp), but ranks lower on the screen on growth and core RoA relative to ICICI.',
    f'**Federal Bank, City Union Bank and South Indian Bank** gain in FY27E but the benefit fades in FY28E ({S28[4][5]:+.1f}bp, {S28[6][5]:+.1f}bp and {S28[7][5]:+.1f}bp) as term deposits reprice. Our positive view on them rests on franchise-specific improvement and not on the rate cycle.',
    'The screen compares standalone banks and gives no value to subsidiaries, so it can differ from our ratings, most for HDFC Bank, ICICI Bank and Axis Bank.'])
views = [
    'Best large-bank franchise on core RoA, with a positive rate effect in both years. Premium valuation already reflects much of it.',
    'Repo-linked share is high and Q2 was guided as the margin bottom. Rank is held down by slower growth; subsidiaries are not in the screen.',
    'High repo-linked share and a good rate benefit; low sensitivity in the bond book relative to profit.',
    'High core RoA and strong growth; the highest valuation in the group limits the screen rank.',
    'Margin has improved over the year, but the rate gain fades in FY28E as deposits reprice.',
    'Margin above 4%, core RoA about 2% and high RoE at a moderate valuation.',
    'Margin rising through the year; FY28E rate gain is small because deposit repricing catches up.',
    'Low valuation, but a low repo-linked share and a negative FY28E rate effect. Gold loans drive growth.',
    'Ranks first: low valuation, high core RoA and the largest base-case NIM gain. Liquidity in the stock is a point to weigh.',
    'Cheap, but deposit cost is the highest among the older banks and the FY28E rate effect is negative.',
    'Cheapest on P/ABV with a good base-case rate benefit; core RoA still has to improve.',
    'Recovery story. Low repo-linked share gives a negative rate effect in FY28E; core RoA is the lowest.',
    'Fresh equity lifts growth capacity; return ratios are still low.',
    'Low return ratios; AT1 court ruling is a capital overhang not in our model.',
    'High margin and low valuation; microfinance asset quality is the main risk and the rate effect turns slightly negative.',
    'Fast growth and good RoA, but a large fixed-rate book gives the biggest negative rate effect and the valuation is high.',
    'Strong CASA and growth; return ratios are recovering and the rate effect is close to nil.']
table_ex('Bank-wise positioning on the theme', 'Company, Sunidhi Research', [['Bank', 'How it is placed']] + [[BANKS[i], views[i]] for i in range(N)], [4.4, 13.8], size=8, wrap_left=True)
sub('Common views, tested against our work')
claims = [['Market view', 'Our verdict', 'Evidence'],
          ['Private banks gain more than PSU banks from hikes as more of their floating loans are repo-linked', 'Not supported', f'FY28E base-case PAT effect {pc(b28[7])}% against {pc(p28[7])}% for PSU banks; fixed-rate books and costlier term money offset the faster reset.'],
          ['Margins will rise through the cycle', 'Only partly', f'NIM gain of {b27[5]:.1f}bp in FY27E and {b28[5]:.1f}bp in FY28E in the base case; {x28[5]:+.1f}bp in the stress case.'],
          ['Rising bond yields are a major risk to private bank profit', 'Not supported', f'+50bp costs about ₹{abs(bn(BM[50][N][2])):.0f}bn through profit and loss, {abs(BM[50][N][5]) * 100:.1f}% of FY27E pre-tax profit.'],
          ['Faster loan growth than deposits is not a problem', 'Watch', f'CASA ratio down {casa[3] - casa[7]:.1f} percentage points in a year; fresh term-deposit rates have started to rise.']]
table_ex('Market views and what our numbers show', 'Sunidhi Research', claims, [5.4, 2.6, 10.2], size=8, wrap_left=True)
sub('What would change our view')
bullets(['**Positive:** further repo hikes without a matching rise in deposit rates; liquidity staying easy; FCNR(B) money replacing bulk deposits; bond yields falling back.',
         '**Negative:** a sharp rise in bulk and term-deposit rates; savings money moving into term deposits; slower loan growth as lending rates rise; slippages in microfinance, unsecured, small-business or gold loans.',
         '**Policy:** any change in MCLR or external-benchmark reset rules, or in the treatment of HTM at the ECL transition.'])

# ================================================================ 9 workings
chapter('Workings and assumptions')
para('This section sets out how every number in the theme is built, so that the reader can test or change it. All working is done in Rs crore in the supporting workbook and shown here in ₹ bn. The estimates are standalone.')
sub('Step 1: starting point')
bullets(['**Universe:** 17 private sector banks, including AU Small Finance Bank (converted to a universal bank) and IDFC First Bank.',
         '**Reported data:** Q2FY27 investor presentations, results and earnings calls; RBI data on lending and deposit rates, credit, deposits and sectoral deployment; our quarterly bank review (IndusInd and Yes Bank are taken from their models).',
         '**Estimates:** our model of each bank (FY26 actual, FY27E and FY28E). They are taken to include the 25bp hike of October 2026 but not the 50bp hike of December. If a model already assumes part of the December move, the rate effect is overstated for that bank.'])
sub('Step 2: loan mix and funding mix')
rows = [['Bank', 'CASA ratio (%)', 'Domestic loans (%)', 'Repo / EBLR (%)', 'T-bill (%)', 'MCLR (%)', 'Fixed and other (%)', 'FCNR(B) (US$ bn)', 'Domestic funding (%)']]
for r in INP:
    rows.append([r[0], pc(r[1]), pc(r[2], 0), pc(r[3], 0), pc(r[4], 0), pc(r[5], 0), pc(r[6], 0), f2(r[7]), pc(r[15], 0)])
table_ex('Inputs by bank', 'Company, Sunidhi Research. Loan benchmark mix is assumed in part for HDFC, Kotak, South Indian, DCB, Karnataka, IndusInd, Yes and AU; domestic share is assumed except for Axis; some FCNR(B) amounts are estimates', rows, [4.2] + [1.75] * 8, size=7.5)
AS = [r for r in W['Inputs'] if r and len(r) > 3 and isinstance(r[1], (int, float)) and isinstance(r[3], (int, float)) and r[0] not in BANKS]
afmt = lambda label, v: f'{v:.0f}bp' if 'bp)' in label else f'{v * 100:.0f}%'
table_ex('Scenario assumptions', 'Sunidhi Research', [['Assumption', 'Upside', 'Base', 'Stress']] + [[r[0], afmt(r[0], r[1]), afmt(r[0], r[2]), afmt(r[0], r[3])] for r in AS], [11.2, 2.3, 2.3, 2.3], size=8)
para('**General assumptions:** tax rate 25.17%; ₹95 per US dollar for FCNR(B); current account share of deposits set bank by bank; interest-earning assets 93% of total assets; other liabilities 4% of total assets (used to derive borrowings). The December hike applies to 32% of FY27 (about four months) and the assumed February hike to 15%.')
sub('Step 3: the net interest income formula')
table([['Item', 'Calculation'],
       ['A. Extra loan interest', 'Average advances × domestic share × (repo share × pass-through + T-bill share × pass-through + MCLR share × pass-through for the year) × effective hike'],
       ['B. Extra deposit cost', 'Average deposits × domestic share × [term-deposit share × share repriced × (pass-through × effective hike + competitive cost) + savings share × savings pass-through × effective hike]'],
       ['Term-deposit share', '1 − CASA ratio − FCNR(B) share of deposits'],
       ['C. Extra borrowing cost', 'Borrowings × domestic share × share repriced × effective hike; borrowings = average total assets × 96% − average deposits − average net worth'],
       ['Effective hike', 'FY27E: 50bp × 32% + February hike × 15%. FY28E: the full hikes'],
       ['Change in NII', 'A − B − C'],
       ['NIM effect (bp)', 'Change in NII ÷ (average total assets × 93%)'],
       ['Change in PAT', 'Change in NII × (1 − tax rate)']], [4.2, 14.0], size=8.5, wrap_left=True)
m = MD['ICICI Bank']
avg = lambda g: (m[col(g, 0)] + m[col(g, 1)]) / 2
inp = INP[0]
adv, dep, ta, nw = avg(5), avg(6), avg(8), avg(9)
mix = inp[3] + inp[4] + inp[5] * 0.10
hk = 50 * 0.32 + 25 * 0.15
fc = inp[7] * 95 * 100 / m[col(6, 1)]
td_ = 1 - inp[1] - fc
dbp = td_ * 0.15 * (0.8 * hk + 5)
A = adv * inp[2] * mix * hk / 1e4
Bv = dep * inp[15] * dbp / 1e4
borr = ta * 0.96 - dep - nw
C = borr * inp[15] * 0.4 * hk / 1e4
print('worked', A, Bv, C, S27[0][1:5])
assert abs((A - Bv - C) - S27[0][4]) < 2, (A - Bv - C, S27[0][4])
rows = [['Line', 'Working', '₹ bn'],
        ['Effective hike', '50 × 32% + 25 × 15%', f'{hk:.2f}bp'],
        ['Average advances FY26 and FY27E', '', f0(bn(adv))],
        ['Loan share that reprices', f'{inp[3] * 100:.0f}% repo + {inp[4] * 100:.0f}% T-bill + {inp[5] * 100:.0f}% MCLR × 10%', f'{mix * 100:.1f}%'],
        ['A. Extra loan interest', f'advances × {inp[2] * 100:.0f}% domestic × {mix * 100:.1f}% × {hk:.2f}bp', f1(bn(A))],
        ['Average deposits', '', f0(bn(dep))],
        ['Term-deposit share', f'1 − {inp[1] * 100:.1f}% CASA − {fc * 100:.1f}% FCNR(B)', f'{td_ * 100:.1f}%'],
        ['B. Extra deposit cost', f'deposits × {inp[15] * 100:.0f}% × {td_ * 100:.1f}% × 15% × (80% × {hk:.2f} + 5)bp', f1(bn(Bv))],
        ['Borrowings', 'total assets × 96% − deposits − net worth', f0(bn(borr))],
        ['C. Extra borrowing cost', f'borrowings × {inp[15] * 100:.0f}% × 40% × {hk:.2f}bp', f1(bn(C))],
        ['Change in NII', 'A − B − C', f1(bn(A - Bv - C))],
        ['NIM effect', 'change in NII ÷ (average assets × 93%)', f'{S27[0][5]:+.1f}bp'],
        ['Change in PAT', f'change in NII × (1 − 25.17%); {S27[0][7] * 100:+.1f}% of model PAT', f1(bn(S27[0][6]))]]
table_ex('Worked example: ICICI Bank, base case FY27E', 'Sunidhi Research', rows, [5.0, 10.4, 2.8], size=8)
sub('Step 4: treasury')
bullets(['**Reported gains** are profit on sale and revaluation of investments from each bank’s results. Karur Vysya and Tamilnad Mercantile do not report the figure; Yes Bank includes interest on tax refunds.',
         '**Core gains** remove identified one-off sale gains (IndusInd, about ₹1bn in Q2FY27). **H2 implied by model** is the FY27E model figure less the first-half reported gains.',
         '**At risk** is the after-tax amount by which the model’s second half exceeds the first-half core figure.'])
sub('Step 5: bond-price sensitivity')
para('Loss = book value × modified duration × rise in yield. It is applied separately to AFS (taken to reserve), FVTPL (taken to profit and loss) and HTM (economic only), and a parallel move in the yield curve is assumed.')
rows = [['Book (Axis Bank)', 'Size (₹ bn)', 'Modified duration', 'Yield move', 'Loss (₹ bn)']]
ax_ = INP[2]
for lab, bi, di, r_ in [('AFS', 9, 11, 1), ('FVTPL', 10, 12, 2), ('HTM', 8, 13, 3)]:
    loss = ax_[bi] * ax_[di] * 0.005
    assert abs(loss + BM[50][2][r_]) < 2
    rows.append([lab, f0(bn(ax_[bi])), f2(ax_[di]), '+50bp', f1(bn(loss))])
table_ex('Worked example: +50bp on Axis Bank', 'Company, Sunidhi Research', rows, [5, 3.3, 3.3, 3.3, 3.3], size=8.5)
sub('Step 6: comparison screen')
para('Each bank is ranked on five measures: P/ABV FY28E (lower is better, weight 30), core RoA FY27E, which excludes after-tax treasury gains (30), loan growth FY26-28E (20), base-case rate benefit to FY28E PAT (10) and the after-tax marked bond loss from a 50bp rise against net worth (10). The weighted rank gives the score; lower is better. The weights are our choice and change the order.')
sub('Limits of the work')
bullets(['The sensitivity does not model loan-volume effects, movement from CASA to term deposits, deposit-rate changes made before December, or slower loan growth at higher rates.',
         'Loan benchmark mix is partly assumed for eight banks and the investment split is assumed for 11 of the 17 (HTM 75%, AFS 18%, FVTPL 7%). Durations are disclosed for only four banks; the others assume AFS 2.5, FVTPL 2.0 and HTM 5.0 years.',
         'Margin bases differ: HDFC and several others report cost of funds rather than deposit cost, and some loan yields are our computation.',
         'FY26A treasury of HDFC Bank includes the gain on the HDB Financial Services stake sale. Earlier years are affected by mergers (HDFC Bank from FY24, AU from FY25).',
         'Yes Bank is shown as reported, before the Supreme Court ruling on AT1 bonds. Ratio definitions follow each bank model and can differ from reported figures.',
         'The one-time ECL mark on the HTM book is not computed.'])

# ================================================================ 10 bank financials
chapter('Bank-wise financial summary')
para('Standalone, year ending 31 March. ₹ bn unless stated; ratios in %. FY24-FY26 actual, FY27E-FY28E our estimates (before the 4 December hike). P/E, P/BV and P/ABV are on the price shown.', size=9)
SPEC1 = [('Profit and loss (₹ bn)', [('Interest earned', 'Interest Earned', 'm'), ('Interest expended', 'Interest expended', 'm'), ('Net interest income', 'Net interest income', 'M'), ('Non-interest income', 'Non-interest income', 'm'), ('Net total income', 'Net total income', 'm'),
                                     ('Operating expenses', 'Operating expenses', 'm'), ('Pre-provision profit', 'Pre- provisioning', 'M'), ('Provisions and contingencies', 'Provision & Contingency', 'm'), ('Profit before tax', 'PBT', 'm'), ('Tax', 'Tax', 'm'), ('Net profit', 'PAT', 'M')]),
         ('Balance sheet (₹ bn)', [('Equity capital', 'Equity Capital', 'm'), ('Reserves', 'Reserves', 'm'), ('Net worth', 'Networth', 'M'), ('Deposits', 'Deposits', 'm'), ('Borrowings', 'Borrowings', 'm'), ('Other liabilities and provisions', 'Other Liabilities', 'm'), ('Total liabilities', 'Total Liabilities', 'M'),
                                   ('Cash with RBI', 'Cash', 'm'), ('Balances with banks and call money', 'Balances with Banks', 'm'), ('Investments', 'Investments', 'm'), ('Advances', 'Advances', 'm'), ('Fixed assets', 'Fixed Assets', 'm'), ('Other assets', 'Other Assets', 'm'), ('Total assets', 'Total Assets', 'M')]),
         ('Growth (% yoy)', [('Net interest income', 'Net interest income', 'g'), ('Non-interest income', 'Non-interest income', 'g'), ('Pre-provision profit', 'Pre- provisioning', 'g'), ('Net profit', 'PAT', 'g'), ('Advances', 'Advances', 'g'), ('Deposits', 'Deposits', 'g')]),
         ('Asset quality (%)', [('Gross NPA', 'GNPA', 'q'), ('Net NPA', 'NNPA', 'q'), ('Slippage ratio', 'Slippage', 'q'), ('Provision coverage', 'PCR', 'q'), ('Credit cost', 'Credit Costs', 'q')])]
SPEC2 = [('Yields and costs (%)', [('Yield on advances', 'Yield on advances', 'p'), ('Yield on investments', 'Yield on investments', 'p'), ('Cost of deposits', 'Cost of deposits', 'p'), ('Cost of funds', 'Cost of funds', 'p'), ('Net interest margin', 'Net int margin', 'p')]),
         ('Operating indicators (%)', [('Cost to income', 'Cost to income', 'p'), ('CASA ratio', 'CASA ratio', 'p'), ('Other income / total income', 'Other income / Total', 'p')]),
         ('Capital (%)', [('Capital adequacy ratio', 'CAR (%)', 'p'), ('Tier 1', 'Tier 1', 'p'), ('Risk-weighted assets / total assets', 'Risk weighted', 'p')]),
         ('Per share and valuation', [('EPS (₹)', 'EPS', 'e'), ('Book value per share (₹)', 'Book value', 'e'), ('Adjusted book value per share (₹)', 'Adj book value', 'e'), ('P/E (x)', 'EPS', 'pe'), ('P/BV (x)', 'Book value', 'pe'), ('P/ABV (x)', 'Adj book value', 'pe'), ('Return on average assets (%)', 'ROAA', 'p'), ('Return on equity (%)', 'RoE', 'p')]),
         ('DuPont (% of average assets)', [('Net interest income', 'Net Interest Income', 'd'), ('Other income', 'Other Income', 'd'), ('Less: operating expenses', 'Less: Operating', 'd'), ('Less: provisions', 'Less: Provisions', 'd'), ('Less: tax', 'Less: Tax', 'd'), ('Return on assets', 'RoA', 'd'), ('Leverage (x)', 'Leverage', 'e1')])]
fx = xb.create_sheet('Bank_Financials')
fx.column_dimensions['A'].width = 36
MISSING = {}


def bank_rows(i, k_, spec):
    out_, bold = [['Year ending 31 March', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E']], []
    for title, items in spec:
        out_.append([title, '', '', '', '', ''])
        bold.append(len(out_) - 1)
        for lab, key, typ in items:
            if typ == 'g':
                full = pfull(k_, key)
                v = [full[y] / full[y - 1] - 1 if full[y] is not None and full[y - 1] and full[y - 1] > 0 else None for y in range(3, 8)]
            elif typ in ('d', 'e1'):
                v = prow(k_, key, 'Du pont')
                if all(x is None for x in v):
                    v = prow(k_, key)
            else:
                v = prow(k_, key)
            cells = []
            for x in v:
                if x is None:
                    cells.append('n.a.')
                elif typ in ('m', 'M'):
                    cells.append(f0(x / 1000) if abs(x / 1000) >= 100 else f1(x / 1000))
                elif typ == 'q':
                    cells.append('n.a.' if x == 0 else f2(x * 100))
                elif typ in ('p', 'd'):
                    cells.append(f2(x * 100))
                elif typ == 'g':
                    cells.append(f1(x * 100))
                elif typ == 'e':
                    cells.append(f1(x))
                elif typ == 'e1':
                    cells.append('n.a.' if x == 0 else f1(x))
                elif typ == 'pe':
                    cells.append(f2(CMP[i] / x) if x and x > 0 else 'n.a.')
            if all(c == 'n.a.' for c in cells):
                MISSING.setdefault(k_, []).append(lab)
                continue
            out_.append([lab] + cells)
            if typ == 'M':
                bold.append(len(out_) - 1)
    return out_, bold


for i, k_ in enumerate(KEY):
    for pg, spec in enumerate((SPEC1, SPEC2)):
        rows, bold = bank_rows(i, k_, spec)
        tag = f'{rating(i)}, target ₹{tp(i):,}' if tp(i) else 'NR'
        hp = para(f'{BANKS[i]}  |  CMP ₹{CMP[i]:,.0f}  |  {tag}' + ('' if pg == 0 else '  (continued)'), size=11, bold=True, color='8B1E1E', justify=False, after=3, keep=True)
        if pg or i:
            hp.paragraph_format.page_break_before = True
        table(rows, [7.2] + [2.2] * 5, size=8, bold_rows=tuple(bold), keep=False)
        src('Company, Sunidhi Research')
        fx.append([BANKS[i]] + ([] if pg == 0 else ['(continued)']))
        fx.cell(fx.max_row, 1).font = XF(bold=True, color='8B1E1E')
        for j, r in enumerate(rows):
            vals_ = []
            for x in r:
                s = x.replace(',', '')
                if re.fullmatch(r'\(\d+(\.\d+)?\)', s):
                    s = '-' + s[1:-1]
                vals_.append(float(s) if re.fullmatch(r'-?\d+(\.\d+)?', s) else x)
            fx.append(vals_)
            if j == 0 or j in bold:
                for c in fx[fx.max_row]:
                    c.font = XF(bold=True)
                    c.fill = HFILL
        fx.append([])
print('missing rows', MISSING)

# ================================================================ disclaimer
chapter('Disclosures and disclaimer')
disc = open(S + '/disc.txt', encoding='utf-8').read()
body_, tail = disc.split('Sunidhi’s Rating Rationale')
for ln in body_.split('\n')[1:]:
    ln = ln.strip()
    if not ln or ln.startswith('Date'):
        continue
    para(ln, size=8.5, after=4, justify=not ln.startswith(('Analyst Name', 'Tel', 'Email')))
para('Date : 10-12-2026', size=8.5)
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
nt.append(['Sources, method and limits of the underlying working (full formulas are live in Private Bank NIM and Treasury Analysis Q2FY27.xlsx)'])
nt['A1'].font = XF(bold=True)
for r in W['Notes']:
    if r and r[0] and str(r[0])[:1].isdigit():
        nt.append([r[0]])
        nt.cell(nt.max_row, 1).alignment = Alignment(wrap_text=True)
xb.save(OUT + 'Private Bank Thematic Report_Data and Charts.xlsx')
print('exhibits', EXN[0])
