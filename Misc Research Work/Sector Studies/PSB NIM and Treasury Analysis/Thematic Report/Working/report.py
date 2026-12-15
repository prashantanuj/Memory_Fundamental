import json, os, re, sys, calendar, datetime as dt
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
P = json.load(open(S + '/psb.json'))
OUT = 'D:/AI Work/Misc Research Work/Sector Studies/PSB NIM and Treasury Analysis/Thematic Report/'
CH = OUT + 'Charts/'
os.makedirs(CH, exist_ok=True)
NAME = 'PSU Banks NIM and Treasury_Thematic Report_Sunidhi10122026'
PAGES = json.load(open(S + '/pages.json')) if os.path.exists(S + '/pages.json') else {}

RED, TAN, ORG, DARK, GREY, BROWN = '#E8736B', '#CDB09C', '#F2A65A', '#8B1E1E', '#8C8C8C', '#7A5C4A'
PAL = [RED, TAN, ORG, GREY, BROWN, DARK]
plt.rcParams.update({'font.family': 'Calibri', 'font.size': 8, 'axes.spines.top': False, 'axes.spines.right': False,
                     'axes.spines.left': False, 'axes.grid': True, 'axes.grid.axis': 'y', 'grid.color': '#E5E5E5', 'axes.axisbelow': True})

# ---------------------------------------------------------------- data
W = G['w']
BANKS = [r[0] for r in W['Model_Data'][4:13]]
SHORT = ['SBI', 'BoB', 'PNB', 'Canara', 'Union', 'BoI', 'Indian', 'BoM', 'Central']
KEY = ['SBI', 'BOB', 'PNB', 'Canara', 'Union', 'BOI', 'Indian', 'BOM', 'Central']
RV = ['SBI', 'Bank of Baroda', 'PNB', 'Canara Bank', 'Union Bank', 'Bank of India', 'Indian Bank', 'Bank of Mahara', 'Central Bank']
MD = {W['Model_Data'][i][0]: W['Model_Data'][i] for i in range(4, 14)}
TOT = MD['9 PSBs']
col = lambda grp, y: 1 + 3 * grp + y          # grp: NII,Trs,PPoP,PBT,PAT,Adv,Dep,Inv,TA,NW,ABV ; y: 0 FY26, 1 FY27, 2 FY28
INP = [W['Inputs'][i] for i in range(4, 13)]
NT = [W['NIM_Trend'][i] for i in range(4, 13)]
TI = [W['Treasury_Income'][i] for i in range(4, 14)]
SC = [W['Scorecard'][i] for i in range(4, 13)]
NS = W['NIM_Sensitivity']


def sens(case):
    i = next(k for k, r in enumerate(NS) if r and r[0] == case)
    return NS[i + 2:i + 12]


BM = {}
for i, r in enumerate(W['Bond_MTM']):
    if r and r[0] == 'Yield move (bp)':
        BM[int(r[1])] = W['Bond_MTM'][i + 2:i + 12]
RT = G['rates']
rate = {r[0]: r for r in RT}
LATEST = '2026-10'
mlab = lambda s: dt.date(int(s[:4]), int(s[5:7]), 1).strftime('%b-%y')
BLK = G['blk']
REV = G['rev']
Q = G['Q']
rv = lambda tab, i: REV[tab].get(RV[i]) or REV[tab].get(RV[i] + '|rep')
rsum = lambda tab, j: sum((rv(tab, i)[j] or 0) for i in range(9))
HIST = G['hist']


def agg(label):
    out = [0] * 8
    for k, d in HIST.items():
        key = label if label in d else next(x for x in d if x.startswith(label) and 'YoY' not in x)
        out = [a + (b or 0) for a, b in zip(out, d[key])]
    return out


FY = ['FY21', 'FY22', 'FY23', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E']
hist_full = lambda lab, grp: agg(lab)[:5] + [TOT[col(grp, y)] / 100 for y in range(3)]
NII_H, PAT_H, PPOP_H = hist_full('NII', 0), hist_full('PAT', 4), hist_full('PPoP', 2)
TRS_H = [a - b for a, b in zip(agg('PPoP'), agg('PPoP Ex Treasury'))][:5] + [TOT[col(1, y)] / 100 for y in range(3)]


ALIAS = {'ROAE': ('ROAE', 'ROE (%)'), 'RoE': ('RoE', 'RoAE'), 'Cost of deposits': ('Cost of deposit',)}


def prow(k, prefix, section_has=None):
    """first row in a bank's ratio table whose label starts with prefix (optionally within a section)"""
    for pre in ALIAS.get(prefix, (prefix,)):
        for key, v in P[k]['data'].items():
            sec, lab = key.split('::', 1)
            if re.sub(r'\s+', ' ', lab).lower().startswith(pre.lower()) and (section_has is None or section_has.lower() in sec.lower()):
                return v
    return [None] * 5


PROV_H = agg('Provisions')[:5] + [sum(prow(k, 'Provision & Contingency')[y] / P[k]['div'] for k in KEY) for y in (2, 3, 4)]

# ---------------------------------------------------------------- data workbook + charts
xb = openpyxl.Workbook()
idx = xb.active
idx.title = 'Index'
idx.append(['Exhibit', 'Title', 'Source', 'Sheet'])
EXN = [0]
HFILL = PatternFill('solid', fgColor='D9D2C9')


def record(title, source, head, rows, chart=None, fmt='0.00', stacked=False):
    EXN[0] += 1
    n = EXN[0]
    ws = xb.create_sheet(f'Ex{n}')
    ws['A1'] = f'Exhibit {n}: {title}'
    ws['A1'].font = XF(bold=True, color='8B1E1E')
    ws['A2'] = f'Source: {source}'
    ws['A2'].font = XF(italic=True, size=9)
    ws.append([])
    ws.append(head)
    for c in ws[4]:
        c.font = XF(bold=True)
        c.fill = HFILL
        c.alignment = Alignment(wrap_text=True, vertical='center')
    for r in rows:
        ws.append(r)
    for r in ws.iter_rows(min_row=5):
        for c in r[1:]:
            if isinstance(c.value, float):
                c.number_format = fmt
    ws.column_dimensions['A'].width = 34
    for i in range(1, len(head)):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = 15
    if chart:
        kind, series = chart
        c = BarChart() if kind == 'bar' else LineChart()
        for s in series:
            c.add_data(Reference(ws, min_col=s + 1, min_row=4, max_row=4 + len(rows)), titles_from_data=True)
        c.set_categories(Reference(ws, min_col=1, min_row=5, max_row=4 + len(rows)))
        if stacked:
            c.grouping, c.overlap = 'stacked', 100
        c.title = title
        c.width, c.height = 22, 10
        c.x_axis.delete = False
        c.y_axis.delete = False
        ws.add_chart(c, f'A{len(rows) + 7}')
    idx.append([n, title, source, f'Ex{n}'])
    return n


def png(n, full, draw):
    fig, ax = plt.subplots(figsize=(7.1, 2.7) if full else (3.5, 2.35), dpi=220)
    draw(ax)
    fig.tight_layout(pad=0.4)
    path = CH + f'Exhibit_{n:02d}.png'
    fig.savefig(path, bbox_inches='tight', pad_inches=0.03)
    plt.close(fig)
    return path


def legend(ax, n=3):
    ax.legend(loc='upper center', bbox_to_anchor=(0.5, -0.17), ncol=n, frameon=False, fontsize=7)


def bars(labels, series, names, fmt='{:.1f}', value_labels=True, stacked=False, rot=0, pct=False):
    def draw(ax):
        k = len(series)
        w = 0.8 if stacked else 0.8 / k
        bottom = [0] * len(labels)
        for j, (s, nm) in enumerate(zip(series, names)):
            v = [x if x is not None else 0 for x in s]
            xs = [i if stacked else i - 0.4 + w * (j + 0.5) for i in range(len(labels))]
            ax.bar(xs, v, w, bottom=bottom if stacked else None, color=PAL[j % len(PAL)], label=nm)
            if stacked:
                bottom = [a + b for a, b in zip(bottom, v)]
            elif value_labels:
                for x, y, raw in zip(xs, v, s):
                    if raw is not None:
                        ax.text(x, y, '0' if fmt.format(raw) == '-0' else fmt.format(raw), ha='center', va='bottom' if y >= 0 else 'top', fontsize=5.8 if len(labels) * k > 12 else 7)
        ax.set_xticks(range(len(labels)))
        ax.set_xticklabels(labels, rotation=rot, ha='right' if rot else 'center', fontsize=7)
        ax.axhline(0, color='#999999', lw=0.6)
        ax.margins(y=0.14)
        if len(names) > 1 or names[0]:
            legend(ax)
    return draw


def lines(labels, series, names, step=1, label_ends=True, fmt='{:.2f}'):
    def draw(ax):
        for j, (s, nm) in enumerate(zip(series, names)):
            ax.plot(range(len(labels)), s, color=[RED, BROWN, ORG, GREY][j], lw=1.5, label=nm)
            if label_ends:
                for i in (0, len(s) - 1):
                    if s[i] is not None:
                        ax.annotate(fmt.format(s[i]), (i, s[i]), fontsize=6.5, ha='center', va='bottom' if j == 0 else 'top',
                                    xytext=(0, 3 if j == 0 else -3), textcoords='offset points')
        ax.set_xticks(range(0, len(labels), step))
        ax.set_xticklabels(labels[::step], fontsize=6.5, rotation=90 if len(labels) > 10 else 0)
        ax.margins(y=0.15)
        legend(ax, len(series))
    return draw


# ---------------------------------------------------------------- Word helpers
doc = Document()
sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(29.7), Cm(21)
sec.top_margin, sec.bottom_margin = Cm(1.2), Cm(1.2)
sec.left_margin = sec.right_margin = Cm(1.4)
sec.header_distance = sec.footer_distance = Cm(0.5)
CW = 18.2
st = doc.styles['Normal']
st.font.name = 'Calibri'
st.font.size = Pt(10)
st.paragraph_format.space_after = Pt(4)
st.paragraph_format.space_before = Pt(0)
st.paragraph_format.line_spacing = 1.05
for lvl, size in ((1, 14), (2, 11.5)):
    h = doc.styles[f'Heading {lvl}']
    h.font.name = 'Calibri'
    h.element.rPr.rFonts.set(qn('w:asciiTheme'), 'minorHAnsi') if False else None
    for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
        h.element.rPr.rFonts.attrib.pop(qn(a), None)
    h.font.size = Pt(size)
    h.font.bold = True
    h.font.color.rgb = RGBColor(0x8B, 0x1E, 0x1E)
    h.paragraph_format.space_before = Pt(8)
    h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True


def rich(p, text, size=None, color=None, bold=False, italic=False):
    for i, piece in enumerate(text.split('**')):
        if piece:
            r = p.add_run(piece)
            r.bold = bold or i % 2 == 1
            r.italic = italic
            if size:
                r.font.size = Pt(size)
            if color:
                r.font.color.rgb = RGBColor.from_string(color)
    return p


def para(text, size=None, color=None, bold=False, italic=False, justify=True, after=4, keep=False, where=None):
    p = (where or doc).add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY if justify else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.keep_with_next = keep
    return rich(p, text, size, color, bold, italic)


def sub(title, body=()):
    doc.add_heading(title, level=2)
    for t in body:
        para(t)


def bullets(items):
    for t in items:
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_after = Pt(2)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        rich(p, t)


def newpage():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    p = doc.paragraphs[-1]
    p.paragraph_format.space_after = Pt(0)


def chapter(title, page=True):
    h = doc.add_heading(title, level=1)
    if page:
        h.paragraph_format.page_break_before = True
        h.paragraph_format.space_before = Pt(0)


def shade(cell, hexc):
    pr = cell._tc.get_or_add_tcPr()
    e = OxmlElement('w:shd')
    e.set(qn('w:val'), 'clear')
    e.set(qn('w:fill'), hexc)
    pr.append(e)


def borders(tbl, **kw):
    pr = tbl._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement(f'w:{side}')
        e.set(qn('w:val'), kw.get(side, 'nil'))
        e.set(qn('w:sz'), '4')
        e.set(qn('w:color'), 'A6A6A6')
        b.append(e)
    pr.append(b)


def margins(tbl, lr=40):
    pr = tbl._tbl.tblPr
    m = OxmlElement('w:tblCellMar')
    for side in ('left', 'right'):
        e = OxmlElement(f'w:{side}')
        e.set(qn('w:w'), str(lr))
        e.set(qn('w:type'), 'dxa')
        m.append(e)
    pr.append(m)


def fix(tbl, widths):
    """fixed layout with explicit grid widths, so Word cannot auto-resize"""
    lay = OxmlElement('w:tblLayout')
    lay.set(qn('w:type'), 'fixed')
    tbl._tbl.tblPr.append(lay)
    for g, wd in zip(tbl._tbl.tblGrid.findall(qn('w:gridCol')), widths):
        g.set(qn('w:w'), str(int(wd * 567)))
    for row in tbl.rows:
        for c, wd in zip(row.cells, widths):
            c.width = Cm(wd)


def table(rows, widths, size=7.5, header=1, bold_rows=(), band=True, wrap_left=False, container=None, keep=True):
    t = (container or doc).add_table(rows=len(rows), cols=len(widths))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    borders(t, top='single', bottom='single', insideH='single')
    margins(t)
    cells = t._cells
    n = len(widths)
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = cells[i * n + j]
            c.width = Cm(widths[j])
            p = c.paragraphs[0]
            pf = p.paragraph_format
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            pf.keep_with_next = keep and i < len(rows) - 1 and len(rows) < 30
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (j == 0 or wrap_left) else WD_ALIGN_PARAGRAPH.RIGHT
            if i < header and j:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if wrap_left else WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(str(v))
            r.font.size = Pt(size)
            if i < header:
                r.bold = True
                shade(c, 'D9D2C9')
            elif i in bold_rows:
                r.bold = True
                shade(c, 'EDE9E4')
        trpr = t.rows[i]._tr.get_or_add_trPr()
        e = OxmlElement('w:cantSplit')
        trpr.append(e)
        if i < header:
            trpr.append(OxmlElement('w:tblHeader'))
    fix(t, widths)
    return t


def src(text, where=None):
    p = para(f'Source: {text}', size=7.5, italic=True, justify=False, after=6, where=where)
    return p


def extitle(n, title, where=None):
    p = para(f'Exhibit {n}: {title}', size=9, bold=True, justify=False, after=2, keep=True, where=where)
    pr = p._p.get_or_add_pPr()
    bd = OxmlElement('w:pBdr')
    b = OxmlElement('w:bottom')
    for k, v in (('w:val', 'single'), ('w:sz', '6'), ('w:color', '8B1E1E')):
        b.set(qn(k), v)
    bd.append(b)
    pr.append(bd)


def chart_ex(title, source, head, rows, draw, full=True, xchart=None, fmt='0.00', stacked=False):
    n = record(title, source, head, rows, xchart, fmt, stacked)
    return (n, title, source, png(n, full, draw))


def place(a, b=None):
    """one full-width chart, or two side by side"""
    if b is None:
        n, t, s, path = a
        extitle(n, t)
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(path, width=Cm(CW))
        src(s)
        return
    tb = doc.add_table(rows=1, cols=2)
    tb.autofit = False
    borders(tb)
    margins(tb, 60)
    tb.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
    for c, (n, t, s, path) in zip(tb.rows[0].cells, (a, b)):
        c.width = Cm(CW / 2)
        c.paragraphs[0]._p.getparent().remove(c.paragraphs[0]._p)
        extitle(n, t, where=c)
        p = c.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.add_run().add_picture(path, width=Cm(CW / 2 - 0.25))
        src(s, where=c)
    fix(tb, [CW / 2, CW / 2])


def table_ex(title, source, rows, widths, xrows=None, chart=None, **kw):
    n = record(title, source, [str(x) for x in rows[0]], xrows if xrows is not None else rows[1:], chart)
    extitle(n, title)
    table(rows, widths, **kw)
    src(source)


f0 = lambda v: 'n.a.' if v is None else (f'({abs(v):,.0f})' if v < -0.5 else f'{abs(v):,.0f}')
f1 = lambda v: 'n.a.' if v is None else f'{v:,.1f}'
f2 = lambda v: 'n.a.' if v is None else f'{v:,.2f}'
sg = lambda v, d=1: 'n.a.' if v is None else f'{v:+.{d}f}'
pc = lambda v, d=1: 'n.a.' if v is None else f'{v * 100:.{d}f}'
bn = lambda cr: cr / 100                         # Rs crore to Rs bn

S27, S28 = sens('Base case, FY27E'), sens('Base case, FY28E')
U27, U28 = sens('Upside case, FY27E'), sens('Upside case, FY28E')
X27, X28 = sens('Stress case, FY27E'), sens('Stress case, FY28E')
tr = TI[9]
SBI_CMP, SBI_TP = INP[0][14], 1257
UPS = SBI_TP / SBI_CMP - 1

# ================================================================ header, footer, cover
sec.different_first_page_header_footer = True


def header_footer():
    h = sec.header
    t = h.add_table(rows=1, cols=2, width=Cm(CW))
    borders(t)
    a, b = t.rows[0].cells
    a.width, b.width = Cm(6), Cm(CW - 6)
    a.paragraphs[0].add_run().add_picture(S + '/mark.png', height=Cm(0.85))
    p = b.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rich(p, 'Banking Sector Update', 11, bold=True)
    shade(b, 'D9D2C9')
    f = sec.footer.paragraphs[0]
    rich(f, 'Sunidhi Research |', 9)
    f.paragraph_format.tab_stops.add_tab_stop(Cm(CW), 2)
    f.add_run('\t')
    r = f.add_run()
    r.font.size = Pt(9)
    for tag, txt in (('begin', None), (None, 'PAGE'), ('end', None)):
        if tag:
            e = OxmlElement('w:fldChar')
            e.set(qn('w:fldCharType'), tag)
        else:
            e = OxmlElement('w:instrText')
            e.text = txt
        r._r.append(e)


header_footer()
fix(sec.header.tables[0], [6, CW - 6])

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
rich(p, 'PSU Banks NIM and Treasury: margins gain first, the treasury cushion has gone', 12, '8B1E1E', True)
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
    para(text, size=9.5, after=3.5, where=main)


b27, b28, x28 = S27[9], S28[9], X28[9]
ex_head('A new rate-hike cycle has begun', 'The repo rate has moved from 5.25% to 6.00% in two months, with a 25bp hike in October 2026 and 50bp on 4 December. PSU banks enter this cycle with credit growing faster than deposits, a credit-deposit ratio of 82.5% and one-year MCLR already moving up (median 8.90% in November).')
ex_head('Margins gain first', f'With the December hike and one more 25bp that we assume in February 2027, our base case adds about ₹{bn(b27[4]):.0f}bn to FY27E and ₹{bn(b28[4]):.0f}bn to FY28E net interest income (NII) of the nine PSU banks over current estimates. Net interest margin (NIM) improves by {b27[5]:.1f}bp and {b28[5]:.1f}bp, and FY28E profit after tax (PAT) by {pc(b28[7])}%.')
ex_head('The gain is not safe beyond FY27', f'Term deposits reprice with a lag. In our stress case (faster and fuller deposit repricing, part pass-through on loans) FY28E NII is about ₹{abs(bn(x28[4])):.0f}bn lower, NIM {x28[5]:.0f}bp and PAT {pc(x28[7])}%. The rate on fresh term deposits at PSU banks has already risen to 6.33% from 6.10% in a month.')
ex_head('The treasury cushion has gone', f'Core investment gains of the nine, excluding stake-sale gains, fell from ₹{bn(tr[7]):.0f}bn in Q1FY27 to about ₹{bn(tr[8]):.0f}bn in Q2FY27. If the second half stays at that rate, about ₹{bn(tr[20]):.0f}bn ({pc(tr[21])}%) of FY27E PAT is at risk, mostly at SBI.')
ex_head('Bond losses are manageable', f'A further 50bp rise in yields would cost about ₹{abs(bn(BM[50][9][2])):.0f}bn through profit and loss and ₹{abs(bn(BM[50][9][1])):.0f}bn through the available-for-sale (AFS) reserve. The held-to-maturity (HTM) book matters mainly for the one-time mark at the April 2027 move to expected credit loss (ECL).')
ex_head('Earnings, asset quality and capital', f'We estimate PSU bank PAT of ₹{PAT_H[6] / 1000:.2f}tn in FY27E and ₹{PAT_H[7] / 1000:.2f}tn in FY28E (₹{PAT_H[5] / 1000:.2f}tn in FY26). Low net bad loans and capital adequacy of 16-18.5% give room to absorb a margin or bond shock.')
ex_head('Outlook', f'We expect a margin-led second half in FY27, then a test of deposit franchises in FY28. We maintain **Outperform on State Bank of India** with a target price of ₹{SBI_TP:,} (upside {UPS * 100:.0f}% on ₹{SBI_CMP:,.0f}). The other PSU banks are not rated (NR). On our comparison screen Union Bank of India, Central Bank of India and Bank of India rank highest; the screen is not a rating.')
para('**Key estimates: nine PSU banks**', size=9, after=1, keep=True, where=main)
rows = [['₹ bn', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E']]
for lab, ser in [('Net interest income', NII_H), ('Pre-provision profit', PPOP_H), ('Treasury gains', TRS_H), ('Provisions', PROV_H), ('Net profit', PAT_H)]:
    rows.append([lab] + [f'{v:,.0f}' for v in ser[3:]])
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
TOC = ['The investment theme', 'The rate cycle and how it reaches banks', 'Balance sheet: credit, deposits and liquidity', 'Net interest margin: where PSU banks stand', 'What the rate hikes do to margins',
       'Treasury income and the bond book', 'Earnings, asset quality and capital', 'Valuation and view', 'Workings and assumptions', 'Bank-wise financial summary', 'Disclosures and disclaimer']
table([['Section', 'Page']] + [[t, str(PAGES.get(t, ''))] for t in TOC], [15.2, 3.0], size=10, band=False)
para('')
rows = [['Bank', 'CMP (₹)', 'Rating', 'PAT FY26 (₹bn)', 'PAT FY27E (₹bn)', 'PAT FY28E (₹bn)', 'RoA FY27E (%)', 'RoE FY27E (%)', 'P/ABV FY27E (x)', 'P/ABV FY28E (x)']]
for i, k in enumerate(KEY):
    m = MD[BANKS[i]]
    rows.append([BANKS[i], f0(INP[i][14]), 'Outperform' if i == 0 else 'NR', f0(bn(m[col(4, 0)])), f0(bn(m[col(4, 1)])), f0(bn(m[col(4, 2)])), pc(prow(k, 'ROAA')[3], 2), pc(prow(k, 'ROAE')[3]), f2(SC[i][1]), f2(SC[i][2])])
table_ex('PSU banks snapshot', 'Company, Sunidhi Research. CMP is the price used in our working of 8 December 2026', rows, [4.4, 1.4, 1.8, 1.5, 1.5, 1.5, 1.5, 1.5, 1.5, 1.5], size=8)

# ================================================================ 1 theme
chapter('The investment theme')
para('For most of 2025 and early 2026 PSU banks lived with falling rates: loan yields reset down quickly, deposit costs followed slowly and margins narrowed. Two things supported profit through that period, large treasury gains and very low credit cost. The cycle has now turned. Rates are rising, so margins should recover, but the treasury gains that cushioned earnings have almost disappeared. This report asks four questions.')
bullets(['**How much margin do PSU banks gain** from the hikes of October and December 2026 and from a further hike?',
         '**How long does the gain last** once term deposits reprice and banks compete for money to fund 18% loan growth?',
         '**What is left of treasury income**, and how large is the bond-yield risk in the investment book?',
         '**Which banks are best placed** after allowing for valuation, core profitability, growth and rate risk?'])
sub('The answer in one table')
b50 = BM[50][9]
table_ex('What changes for the nine PSU banks', 'Sunidhi Research',
         [['Item', 'Position', 'Our reading'],
          ['NII, base case', f'+₹{bn(b27[4]):.0f}bn FY27E; +₹{bn(b28[4]):.0f}bn FY28E', 'Positive, front-loaded'],
          ['NIM, base case', f'+{b27[5]:.1f}bp FY27E; +{b28[5]:.1f}bp FY28E', 'Modest'],
          ['NIM, stress case', f'{x28[5]:+.1f}bp FY28E', 'Deposit pricing is the swing factor'],
          ['Core treasury gains', f'₹{bn(tr[7]):.0f}bn in Q1FY27 to ₹{bn(tr[8]):.0f}bn in Q2FY27', 'Negative for non-interest income'],
          ['+50bp in bond yields', f'₹{abs(bn(b50[2])):.0f}bn P&L; ₹{abs(bn(b50[1])):.0f}bn AFS reserve', 'Manageable'],
          ['Asset quality and capital', 'Low net NPA; capital adequacy 16-18.5%', 'Supportive']], [4.2, 8.0, 6.0], size=8.5, wrap_left=True)
sub('Why PSU banks are different in this cycle', [
    f'**Loan book.** Between {min(r[3] for r in INP) * 100:.0f}% and {max(r[3] for r in INP) * 100:.0f}% of domestic loans of the nine are linked to the repo rate or another external benchmark and reset within a day to a quarter. The marginal cost of funds based lending rate (MCLR) book, a quarter to two-fifths of loans at most banks, reprices over six to twelve months.',
    '**Funding.** Current and savings account (CASA) deposits, which do not reprice much when rates rise, are about 35% of PSU bank deposits, but the share has slipped over the past year. The incremental rupee of deposit is increasingly a term deposit.',
    '**Investment book.** PSU banks hold a large government bond portfolio, mostly in HTM. Rising yields therefore hurt economic value more than reported profit.',
    '**Valuation.** Most PSU banks trade between 0.6x and 1.3x FY28E adjusted book value (ABV), so the market is not paying for a large margin recovery.'])

# ================================================================ 2 rate cycle
chapter('The rate cycle and how it reaches banks')
repo_ch = {'2018-01': 6.0, '2018-06': 6.25, '2018-08': 6.5, '2019-02': 6.25, '2019-04': 6.0, '2019-06': 5.75, '2019-08': 5.4, '2019-10': 5.15, '2020-03': 4.4, '2020-05': 4.0, '2022-05': 4.4,
           '2022-06': 4.9, '2022-08': 5.4, '2022-09': 5.9, '2022-12': 6.25, '2023-02': 6.5, '2025-02': 6.25, '2025-04': 6.0, '2025-06': 5.5, '2025-12': 5.25, '2026-10': 5.5, '2026-12': 6.0}
months = [r[0] for r in RT if r[1] is not None]
repo, cur = [], 6.0
for mth in months:
    cur = repo_ch.get(mth, cur)
    repo.append(cur)
sub('From easing to tightening', [
    'The policy repo rate was cut from 6.50% to 5.25% during 2025. It was raised to 5.50% in October 2026 and to 6.00% on 4 December 2026. Our models are taken to include the October hike but not the December one.',
    'The last full cycle is a useful guide. Between April 2022 and early 2023 the repo rate rose 250bp. Lending rates moved first and deposit rates caught up over the following year.'])
c1 = chart_ex('Repo rate and PSU bank lending and term-deposit rates since 2018 (%)', 'RBI, Sunidhi Research', ['Month', 'Repo rate', 'PSB lending rate, outstanding', 'PSB term deposit rate, outstanding'],
              [[mlab(m), repo[i], rate[m][1], rate[m][12]] for i, m in enumerate(months)],
              lines([mlab(m) for m in months], [repo, [rate[m][1] for m in months], [rate[m][12] for m in months]], ['Repo rate', 'Lending rate (outstanding)', 'Term deposit rate (outstanding)'], step=6),
              xchart=('line', [1, 2, 3]))
place(c1)
pts = ['2022-04', '2023-03', '2024-03']
chg = lambda i, a, b: (rate[b][i] - rate[a][i]) * 100
rows = [['Rate (%)', 'Apr-22', 'Mar-23', 'Mar-24', 'Change in year 1 (bp)', 'Change in year 2 (bp)']]
for lab, i in [('PSB lending rate, outstanding', 1), ('Private lending rate, outstanding', 2), ('PSB term deposit rate, outstanding', 12), ('Private term deposit rate, outstanding', 13)]:
    rows.append([lab] + [f2(rate[p][i]) for p in pts] + [f'{chg(i, pts[0], pts[1]):+.0f}', f'{chg(i, pts[1], pts[2]):+.0f}'])
table_ex('Transmission in the 2022-24 cycle', 'RBI, Sunidhi Research', rows, [7, 1.8, 1.8, 1.8, 2.9, 2.9], size=8)
para(f'In the first year of that cycle PSU lending rates rose {chg(1, pts[0], pts[1]):.0f}bp and outstanding term-deposit rates {chg(12, pts[0], pts[1]):.0f}bp. In the second year lending rates added only {chg(1, pts[1], pts[2]):.0f}bp while deposit rates added {chg(12, pts[1], pts[2]):.0f}bp. **The margin gain came early and was then given back in part.** We expect the same order this time.')
para('**Why margins still widened in the first year.** The table shows term deposits only. Current and savings account (CASA) deposits, about 35% of PSU bank deposits today, barely reprice when rates rise. Taking term deposits as 60% of the total and CASA cost as unchanged, the cost of total deposits rose about 62bp in the first year against 94bp for lending rates, so margins widened. In the second year it rose about 49bp against 10bp, so part of the gain was given back. This is a simple illustration that leaves out borrowings and the loan-to-deposit ratio.')
sub('Where rates stand today', [
    f'In October 2026 the weighted average lending rate on outstanding rupee loans was {rate[LATEST][1]:.2f}% at PSU banks and {rate[LATEST][2]:.2f}% at private banks. A year of easing had reduced PSU rates by only a small amount, and the October hike has started to lift them.',
    f'On fresh loans PSU banks charged {rate[LATEST][7]:.2f}% against {rate[LATEST][8]:.2f}% at private banks. The gap has narrowed from 113bp to 98bp in a year.',
    f'Deposit pricing has turned. The rate on fresh term deposits at PSU banks was {rate[LATEST][18]:.2f}% in October against {rate["2026-09"][18]:.2f}% in September, and is {abs(rate[LATEST][22]) * 100:.0f}bp above private banks. This is the number to watch.'])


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


place(mclr('One-year MCLR: public sector banks (%)', 'mclr_psb'), mclr('One-year MCLR: private sector banks (%)', 'mclr_pvt'))
MR = G['mclr_rows']
hi = next(i for i, r in enumerate(MR) if r and str(r[0]).startswith('Public Sec'))
hdr = MR[hi]
dcols = [j for j, v in enumerate(hdr) if re.match(r'20\d\d-', str(v))]
cols = [dcols[0]] + dcols[-6:]
rows = [['Bank'] + [mlab(str(hdr[j])[:7]) for j in cols]]
for r in MR[hi + 1:]:
    if not r or r[0] is None or str(r[0]).startswith('Private'):
        break
    nm = str(r[0]).strip()
    if all(isinstance(r[j], (int, float)) for j in cols):
        rows.append([nm] + [f2(r[j]) for j in cols])
table_ex('Public sector banks: one-year MCLR (%)', 'RBI, Sunidhi Research', rows, [5.4] + [1.8] * 7, size=8)
para('Most PSU banks have raised the one-year MCLR since the October hike. MCLR-linked loans pick up the higher rate only at their reset date, so this part of the book supports FY28E more than FY27E.')
BE = G['bench']
c = chart_ex('PSU bank floating-rate rupee loans by benchmark (% share)', 'RBI, Sunidhi Research', ['Quarter', 'External benchmark', 'MCLR', 'Base rate'], [[mlab(r[0]), r[1], r[2], r[3]] for r in BE],
             bars([mlab(r[0]) for r in BE], [[r[1] for r in BE], [r[2] for r in BE], [r[3] for r in BE]], ['External benchmark (EBLR)', 'MCLR', 'Base rate'], stacked=True), full=False, xchart=('bar', [1, 2, 3]), stacked=True)
c2 = chart_ex('External-benchmark share of floating loans (%)', 'RBI, Sunidhi Research', ['Quarter', 'Public', 'Private'], [[mlab(r[0]), r[1], r[4]] for r in BE],
              lines([mlab(r[0]) for r in BE], [[r[1] for r in BE], [r[4] for r in BE]], ['Public', 'Private'], fmt='{:.0f}'), full=False, xchart=('line', [1, 2]))
place(c, c2)
para(f'The external-benchmark share at PSU banks has risen from {BE[0][1]:.0f}% to {BE[-1][1]:.0f}% of floating-rate loans in less than two years. **PSU bank loan yields will react to this cycle faster than they did to the last one**, although private banks, at {BE[-1][4]:.0f}%, are still far more repo-linked.')
sr = openpyxl.load_workbook('D:/AI Work/Banking Industry Data/1 Master Workbooks/Banks MCLR (new).xlsx', data_only=True, read_only=True)['Sector Rates']
sr = [list(r) for r in sr.iter_rows(values_only=True)]
blocks = {}
cur = None
for r in sr:
    if r and isinstance(r[0], str) and r[0].startswith(('Outstanding', 'Fresh')):
        cur = r[0].split()[0]
        blocks[cur] = {}
    elif cur and r and isinstance(r[0], str) and isinstance(r[1], (int, float)):
        blocks[cur][r[0]] = r[1:4]
rows = [['Sector', 'Outstanding rate (%)', '1-year change (bp)', 'Fresh rate (%)', '1-year change (bp)']]
for k, v in blocks['Outstanding'].items():
    fr = blocks['Fresh'].get(k, [None, None, None])
    rows.append([k, f2(v[0]), f'{float(v[2]):+.0f}', f2(fr[0]), f'{float(fr[2]):+.0f}' if fr[2] is not None else 'n.a.'])
table_ex('Sector-wise lending rates of scheduled commercial banks, October 2026', 'RBI, Sunidhi Research', rows, [6.2, 3, 3, 3, 3], size=8)

# ================================================================ 3 balance sheet
chapter('Balance sheet: credit, deposits and liquidity')
SY = G['sys'][-13:]
sub('Credit is running ahead of deposits', [
    f'Bank credit of the scheduled commercial banks stood at ₹{SY[-1][1] / 1000:.1f}tn at end-October 2026, up {SY[-1][2] * 100:.1f}% year on year, against deposit growth of {SY[-1][4] * 100:.1f}% (₹{SY[-1][3] / 1000:.1f}tn). The credit-deposit ratio was {SY[-1][5] * 100:.1f}% against {SY[0][5] * 100:.1f}% a year earlier. This gap is why we do not expect deposit rates to stay still.'])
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
lab13 = [str(x) for x in hdr[1:14]]
pick = lambda p: next(v for k, v in gl.items() if k.startswith(p))
mj = [('Agriculture', pick('Agriculture & Allied')), ('Industry', pick('Industry (Micro')), ('Services', pick('Services')), ('Personal loans', pick('Personal Loans'))]
short13 = [re.sub(r'(\w{3})\w*\.? \d+, 20(\d\d)', r'\1-\2', x) for x in lab13]
a = chart_ex('Credit growth by major sector (% yoy)', 'RBI, Sunidhi Research', ['Month'] + [n for n, _ in mj], [[short13[i]] + [v[i] * 100 for _, v in mj] for i in range(13)],
             lines(short13, [[v[i] * 100 for i in range(13)] for _, v in mj], [n for n, _ in mj], label_ends=False), full=False, xchart=('line', [1, 2, 3, 4]))
segs = [('Gold loans', 'Loans against gold'), ('NBFCs', 'Non-Banking Financial'), ('MSME (micro, small)', 'Micro & Small'), ('Commercial real estate', 'Commercial Real Estate'), ('Large industry', 'Large'), ('Vehicle', 'Vehicle Loans'), ('Infrastructure', 'Infrastructure'), ('Housing', 'Housing (Incl'), ('Credit card', 'Credit Card')]
vals = [(n, pick(p)[-1] * 100) for n, p in segs]
b = chart_ex('Credit growth by segment, October 2026 (% yoy)', 'RBI, Sunidhi Research', ['Segment', 'Growth'], [[n, v] for n, v in vals],
             bars([n for n, _ in vals], [[v for _, v in vals]], [''], fmt='{:.0f}', rot=45), full=False, xchart=('bar', [1]))
place(a, b)
para('Growth is broad. Industry and services are now growing faster than personal loans, helped by lending to non-banking finance companies (NBFCs), small businesses and gold loans. PSU banks have large corporate, agriculture and gold-loan books, so they are well placed to share in this growth.')
sub('PSU banks: loans up faster than deposits', [
    f'Gross advances of the nine PSU banks grew {(rsum("Advances", 7) / rsum("Advances", 3) - 1) * 100:.1f}% year on year to ₹{rsum("Advances", 7) / 1e6:.1f}tn in Q2FY27, while deposits grew {(rsum("Deposits", 7) / rsum("Deposits", 3) - 1) * 100:.1f}% to ₹{rsum("Deposits", 7) / 1e6:.1f}tn. Their CASA ratio fell to {rsum("CASA", 7) / rsum("Deposits", 7) * 100:.1f}% from {rsum("CASA", 3) / rsum("Deposits", 3) * 100:.1f}% a year earlier.'])
a = chart_ex('Nine PSU banks: advances and deposits (₹ tn)', 'Company, Sunidhi Research', ['Quarter', 'Advances', 'Deposits'], [[q, rsum('Advances', j) / 1e6, rsum('Deposits', j) / 1e6] for j, q in enumerate(Q)],
             bars(Q, [[rsum('Advances', j) / 1e6 for j in range(8)], [rsum('Deposits', j) / 1e6 for j in range(8)]], ['Advances', 'Deposits'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0.0')
casa = [rsum('CASA', j) / rsum('Deposits', j) * 100 for j in range(8)]
cdr = [rsum('Advances', j) / rsum('Deposits', j) * 100 for j in range(8)]
b = chart_ex('Nine PSU banks: CASA and credit-deposit ratio (%)', 'Company, Sunidhi Research', ['Quarter', 'CASA ratio', 'CD ratio'], [[q, casa[j], cdr[j]] for j, q in enumerate(Q)],
             lines(Q, [cdr, casa], ['Credit-deposit ratio', 'CASA ratio'], fmt='{:.1f}'), full=False, xchart=('line', [1, 2]), fmt='0.0')
place(a, b)
yoy = lambda tab, i: (rv(tab, i)[7] / rv(tab, i)[3] - 1) * 100
a = chart_ex('Loan and deposit growth by bank, Q2FY27 (% yoy)', 'Company, Sunidhi Research', ['Bank', 'Advances', 'Deposits'], [[SHORT[i], yoy('Advances', i), yoy('Deposits', i)] for i in range(9)],
             bars(SHORT, [[yoy('Advances', i) for i in range(9)], [yoy('Deposits', i) for i in range(9)]], ['Advances', 'Deposits'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0.0')
ratio = lambda i, j: rv('CASA', i)[j] / rv('Deposits', i)[j] * 100
b = chart_ex('CASA ratio by bank (%)', 'Company, Sunidhi Research. Computed on total deposits', ['Bank', 'Q2FY26', 'Q2FY27'], [[SHORT[i], ratio(i, 3), ratio(i, 7)] for i in range(9)],
             bars(SHORT, [[ratio(i, 3) for i in range(9)], [ratio(i, 7) for i in range(9)]], ['Q2FY26', 'Q2FY27'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0.0')
place(a, b)
para('Banks with a higher CASA share, such as Bank of Maharashtra and Central Bank of India, have more protection when deposit rates rise. Canara Bank and Bank of India depend more on term and bulk money. Foreign currency non-resident (FCNR(B)) deposits raised through the swap window replaced some bulk deposits in Q2FY27; this money is fixed-rate and does not reprice with the repo.')

# ================================================================ 4 NIM
chapter('Net interest margin: where PSU banks stand')
npub, npvt = REV['NIM_Public'], REV['NIM_Private']
sub('The decline has stopped', [
    f'The simple average NIM of the nine PSU banks fell from {npub[0][1] if False else 3.18:.2f}% in Q2FY25 to {npub[-5][1]:.2f}% in Q2FY26 and has since held near that level, at {npub[-1][1]:.2f}% in Q2FY27. Private banks are higher at {npvt[-1][1]:.2f}% but their margin is still moving down.'])
d1 = npub[-12:]
d2 = dict((q, v) for q, v in npvt)
place(chart_ex('Average NIM: public and private banks (%)', 'Company, Sunidhi Research. Simple average of banks as tracked in our quarterly review (domestic NIM for some banks)', ['Quarter', 'Public', 'Private'], [[q, v, d2[q]] for q, v in d1],
               lines([q for q, _ in d1], [[v for _, v in d1], [d2[q] for q, _ in d1]], ['Public sector banks', 'Private sector banks']), xchart=('line', [1, 2])))
rows = [['Bank', 'NIM Q2FY26', 'NIM Q1FY27', 'NIM Q2FY27', 'QoQ (bp)', 'Loan yield Q2FY27', 'Deposit cost Q2FY27', 'Yield less cost']]
for r in NT:
    rows.append([r[0] + (' *' if r[0] == 'Bank of Maharashtra' else ''), f2(r[1]), f2(r[2]), f2(r[3]), sg(r[4], 0), f2(r[8]), f2(r[13]), f2(r[16])])
table_ex('Margin, loan yield and deposit cost by bank (%)', 'Company, Sunidhi Research. Global NIM; * Bank of Maharashtra domestic (global 3.86%)', rows, [4.6, 1.8, 1.8, 1.8, 1.6, 2.2, 2.2, 2.0], size=8)
a = chart_ex('Loan yield: Q2FY26 against Q2FY27 (%)', 'Company, Sunidhi Research', ['Bank', 'Q2FY26', 'Q2FY27'], [[SHORT[i], NT[i][6], NT[i][8]] for i in range(9)],
             bars(SHORT, [[NT[i][6] for i in range(9)], [NT[i][8] for i in range(9)]], ['Q2FY26', 'Q2FY27'], fmt='{:.1f}'), full=False, xchart=('bar', [1, 2]))
b = chart_ex('Cost of deposits: Q2FY26 against Q2FY27 (%)', 'Company, Sunidhi Research', ['Bank', 'Q2FY26', 'Q2FY27'], [[SHORT[i], NT[i][11], NT[i][13]] for i in range(9)],
             bars(SHORT, [[NT[i][11] for i in range(9)], [NT[i][13] for i in range(9)]], ['Q2FY26', 'Q2FY27'], fmt='{:.1f}'), full=False, xchart=('bar', [1, 2]))
place(a, b)
table_ex('What managements say on margins', 'Company earnings calls, Q2FY27, Sunidhi Research', [['Bank', 'Management view']] + [[r[0], r[17]] for r in NT], [5.0, 13.2], size=8.5, wrap_left=True)
sub('Reading the quarter', [
    'Loan yields fell by 22bp to 49bp over the year as the 2025 rate cuts passed through, but deposit costs fell too, by up to 47bp. In Q2FY27 yields were flat to higher at most banks. Bank of Maharashtra and Indian Bank keep the widest gap between loan yield and deposit cost, and Bank of Baroda and Punjab National Bank the narrowest.',
    'Managements are positive on the second half. Several have indicated a first-quarter gain of about 5bp to 9bp from each 25bp hike, before deposits reprice.'])

# ================================================================ 5 sensitivity
chapter('What the rate hikes do to margins')
sub('How the money moves', [
    'A repo hike works through four channels, in this order: repo-linked and other external-benchmark loans reset almost at once; borrowings reprice within months; MCLR loans reset over the following year; and term deposits reprice as they mature. The NII effect in any year is the extra interest on loans less the extra cost of deposits and borrowings. The full method is set out in the section on workings and assumptions.'])
sc_rows = [['Scenario', 'What it assumes'],
           ['Upside', 'Hikes of 50bp (December) and 50bp (February). Slow deposit repricing: 50% of term deposits by FY28, 60% pass-through of the repo move, no extra competitive cost.'],
           ['Base', 'Hikes of 50bp and 25bp. 60% of term deposits reprice by FY28, 80% pass-through, 15bp of extra cost from competition for deposits.'],
           ['Stress', 'Hikes of 50bp and 25bp. 70% of term deposits reprice by FY28, 90% pass-through, 25bp of competitive cost, 85% pass-through to repo loans and slower MCLR repricing.']]
table_ex('Three scenarios', 'Sunidhi Research', sc_rows, [2.4, 15.8], size=8.5, wrap_left=True)
rows = [['Bank', 'NII FY27E (₹bn)', 'NII FY28E (₹bn)', 'NIM FY27E (bp)', 'NIM FY28E (bp)', 'PAT FY27E (%)', 'PAT FY28E (%)', 'RoA FY28E (bp)']]
for i in range(10):
    x, y = S27[i], S28[i]
    rows.append([x[0], sg(bn(x[4]), 0), sg(bn(y[4]), 0), sg(x[5]), sg(y[5]), sg(x[7] * 100), sg(y[7] * 100), sg(y[8])])
table_ex('Base case: change against our current estimates', 'Sunidhi Research', rows, [5.0] + [1.88] * 7, size=8, bold_rows=(10,))
a = chart_ex('NIM effect in FY28E by scenario (bp)', 'Sunidhi Research', ['Bank', 'Upside', 'Base', 'Stress'], [[SHORT[i], U28[i][5], S28[i][5], X28[i][5]] for i in range(9)],
             bars(SHORT, [[U28[i][5] for i in range(9)], [S28[i][5] for i in range(9)], [X28[i][5] for i in range(9)]], ['Upside', 'Base', 'Stress'], fmt='{:.0f}'), xchart=('bar', [1, 2, 3]), fmt='0.0')
place(a)
rows = [['Case', 'NII (₹bn)', 'NIM (bp)', 'PAT (₹bn)', 'PAT (%)']]
for nm, blk_ in [('Upside FY27E', U27), ('Upside FY28E', U28), ('Base FY27E', S27), ('Base FY28E', S28), ('Stress FY27E', X27), ('Stress FY28E', X28)]:
    t = blk_[9]
    rows.append([nm, sg(bn(t[4]), 0), sg(t[5]), sg(bn(t[6]), 0), sg(t[7] * 100)])
table_ex('Nine PSU banks: all scenarios', 'Sunidhi Research', rows, [6, 3, 3, 3, 3], size=8.5)
sub('Reading the results', [
    f'In the base case the gain is positive for all nine banks in FY27E. It stays positive in FY28E but narrows sharply at State Bank of India ({S28[0][5]:+.1f}bp), which has a larger share of MCLR, T-bill and fixed-rate loans and a very large term-deposit book. Union Bank, Bank of Maharashtra, Central Bank and Indian Bank keep more of the gain.',
    f'The upside case is much larger in FY28E ({U28[9][5]:+.1f}bp) because further hikes keep loan yields rising while deposits lag. The stress case turns the sign: {X28[9][5]:+.1f}bp, or PAT {X28[9][7] * 100:+.1f}%. **The size of the hikes matters less than how fully banks have to pass them to depositors.**'])
grid_i = next(i for i, r in enumerate(NS) if r and str(r[0]).startswith('Total hike'))
gr = NS[grid_i:grid_i + 6]
rows = [['Total further hikes / term-deposit pass-through'] + [f'{x * 100:.0f}%' for x in gr[0][1:5]]] + [[f'{r[0]:.0f}bp'] + [sg(v) for v in r[1:5]] for r in gr[1:]]
table_ex('FY28E NIM effect (bp): size of hikes against deposit pass-through', 'Sunidhi Research', rows, [7, 2.6, 2.6, 2.6, 2.6], size=8.5)
cal = [r for r in NS if r and r[0] in BANKS and len(r) > 2 and isinstance(r[2], (int, float)) and r[3] is not None and r[4] is None]
cal_i = next(i for i, r in enumerate(NS) if r and str(r[0]).startswith('Calibration'))
rows = [['Bank', 'Our estimate (bp)', 'Management indication (bp)']] + [[r[0], f1(r[1]), r[2] if isinstance(r[2], str) else f1(r[2])] for r in NS[cal_i + 2:cal_i + 11]]
table_ex('Check: first-quarter NIM effect of a 25bp hike', 'Company earnings calls, Sunidhi Research', rows, [8, 4, 5], size=8)
para('Where managements have given a number, our first-quarter estimate is within about 2bp of it. We are somewhat above Bank of India and Indian Bank.')

# ================================================================ 6 treasury
chapter('Treasury income and the bond book')
sub('A cushion that is no longer there', [
    f'Investment gains were an important support in FY24-26. The nine PSU banks booked about ₹{TRS_H[5]:.0f}bn in FY26. Our estimates carry ₹{TRS_H[6]:.0f}bn for FY27E and ₹{TRS_H[7]:.0f}bn for FY28E. The risk is that even these are too high.'])
a = chart_ex('Treasury gains of nine PSU banks (₹ bn)', 'Company, Sunidhi Research', ['Year', 'Treasury gains'], [[y, TRS_H[i]] for i, y in enumerate(FY)],
             bars(FY, [TRS_H], [''], fmt='{:.0f}'), full=False, xchart=('bar', [1]), fmt='0')
share = [TRS_H[i] / PPOP_H[i] * 100 for i in range(8)]
b = chart_ex('Treasury gains as a share of pre-provision profit (%)', 'Company, Sunidhi Research', ['Year', 'Share'], [[y, share[i]] for i, y in enumerate(FY)],
             lines(FY, [share], ['Treasury / pre-provision profit'], fmt='{:.1f}'), full=False, xchart=('line', [1]), fmt='0.0')
place(a, b)
qq = ['Q2FY26', 'Q1FY27', 'Q2FY27']
a = chart_ex('Quarterly investment gains: reported and core (₹ bn)', 'Company, Sunidhi Research. Core excludes stake-sale gains', ['Quarter', 'Reported', 'Core'], [[qq[j], bn(tr[1 + j]), bn(tr[6 + j])] for j in range(3)],
             bars(qq, [[bn(tr[1 + j]) for j in range(3)], [bn(tr[6 + j]) for j in range(3)]], ['Reported', 'Core'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0')
b = chart_ex('Core investment gains by bank (₹ bn)', 'Company, Sunidhi Research', ['Bank', 'Q1FY27', 'Q2FY27'], [[SHORT[i], bn(TI[i][7]), bn(TI[i][8])] for i in range(9)],
             bars(SHORT, [[bn(TI[i][7]) for i in range(9)], [bn(TI[i][8]) for i in range(9)]], ['Q1FY27', 'Q2FY27'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0.0')
place(a, b)
rows = [['Bank (₹ bn)', 'Q2FY26 core', 'Q1FY27 core', 'Q2FY27 core', 'H1FY27 core', 'Model FY27E', 'H2 implied by model', 'PAT at risk: H2 at 2x Q2', '% of FY27E PAT']]
for i in range(10):
    t = TI[i]
    rows.append([t[0], f0(bn(t[6])), f0(bn(t[7])), f0(bn(t[8])), f0(bn(t[11])), f0(bn(t[12])), f0(bn(t[13])), f0(bn(t[20])), pc(t[21])])
table_ex('Treasury gains and what is at risk', 'Company, Sunidhi Research', rows, [4.4] + [1.72] * 8, size=7.5, bold_rows=(10,))
para('The reported Q2FY27 figure was high because of stake sales: State Bank of India sold part of its holding in SBI Funds Management, and Bank of Baroda and Indian Bank also booked gains. Without them core gains almost vanished as bond yields rose. Yield-driven mark-to-market losses and the absence of profitable bond sales are likely to continue while rates are rising. **Investors should not extrapolate the reported number.**')
sub('The bond book', [
    'The 10-year government bond yield was 7.18% at end-September 2026 against 6.58% a year earlier. Securities in AFS pass mark-to-market changes to a reserve in net worth, those at fair value through profit and loss (FVTPL) to the profit and loss account, and HTM securities are not marked.'])
rows = [['Bank', 'HTM (₹bn)', 'AFS (₹bn)', 'FVTPL (₹bn)', 'HTM share (%)', 'Duration AFS', 'Duration FVTPL', 'Duration HTM']]
for r in INP:
    tot_ = r[8] + r[9] + r[10]
    rows.append([r[0], f0(bn(r[8])), f0(bn(r[9])), f0(bn(r[10])), pc(r[8] / tot_, 0), f2(r[11]), f2(r[12]), f2(r[13])])
table_ex('Investment book and modified duration, Q2FY27', 'Company, Sunidhi Research. Some durations are our assumption (see workings)', rows, [4.6] + [1.94] * 7, size=8)
a = chart_ex('+50bp in yields: marked loss by bank (₹ bn)', 'Sunidhi Research', ['Bank', 'AFS (reserve)', 'FVTPL (P&L)'], [[SHORT[i], -bn(BM[50][i][1]), -bn(BM[50][i][2])] for i in range(9)],
             bars(SHORT, [[-bn(BM[50][i][1]) for i in range(9)], [-bn(BM[50][i][2]) for i in range(9)]], ['AFS (reserve)', 'FVTPL (P&L)'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0')
b = chart_ex('+50bp in yields: after-tax loss, % of net worth', 'Sunidhi Research', ['Bank', 'AFS', 'HTM (not booked)'], [[SHORT[i], -BM[50][i][6] * 100, -BM[50][i][7] * 100] for i in range(9)],
             bars(SHORT, [[-BM[50][i][6] * 100 for i in range(9)], [-BM[50][i][7] * 100 for i in range(9)]], ['AFS', 'HTM (not booked)'], fmt='{:.1f}'), full=False, xchart=('bar', [1, 2]), fmt='0.0')
place(a, b)
rows = [['Yield move', 'AFS to reserve (₹bn)', 'FVTPL to P&L (₹bn)', 'HTM economic (₹bn)', 'FVTPL, % of FY27E PBT', 'AFS after tax, % of net worth', 'HTM after tax, % of net worth']]
for mv in (-25, 25, 50, 75):
    t = BM[mv][9]
    rows.append([f'{mv:+d}bp', sg(bn(t[1]), 0), sg(bn(t[2]), 0), sg(bn(t[3]), 0), sg(t[5] * 100), sg(t[6] * 100), sg(t[7] * 100)])
table_ex('Nine PSU banks: bond-yield sensitivity', 'Sunidhi Research', rows, [2.6] + [2.6] * 6, size=8.5)
sub('Expected credit loss transition', [
    'The move to ECL provisioning from 1 April 2027 includes a one-time fair valuation of the HTM book. Several managements have flagged it. We have not computed the amount, which will depend on yields on that date and on the transition rules. State Bank of India puts its net loan-side impact at about ₹195bn, phased over four years, with HTM fair valuation a possible further upside risk to that figure. A high yield at March 2027 would raise the mark for the sector.'])

# ================================================================ 7 earnings, AQ, capital
chapter('Earnings, asset quality and capital')
sub('Profit growth slows, then picks up', [
    f'Nine-bank PAT rose from ₹{PAT_H[0]:.0f}bn in FY21 to ₹{PAT_H[5] / 1000:.2f}tn in FY26 as provisions fell. We estimate ₹{PAT_H[6] / 1000:.2f}tn in FY27E (+{(PAT_H[6] / PAT_H[5] - 1) * 100:.0f}%) and ₹{PAT_H[7] / 1000:.2f}tn in FY28E (+{(PAT_H[7] / PAT_H[6] - 1) * 100:.0f}%), before the rate effect of the December hike. The next leg has to come from NII and cost control, not from lower credit cost.'])


def yrchart(title, series, fmt='0'):
    return chart_ex(title, 'Company, Sunidhi Research', ['Year', 'Value'], [[y, series[i]] for i, y in enumerate(FY)], bars(FY, [series], [''], fmt='{:.0f}'), full=False, xchart=('bar', [1]), fmt=fmt)


place(yrchart('Net interest income (₹ bn)', NII_H), yrchart('Pre-provision profit (₹ bn)', PPOP_H))
place(yrchart('Provisions and contingencies (₹ bn)', PROV_H), yrchart('Profit after tax (₹ bn)', PAT_H))


def aq(prefix, i, y):
    v = prow(KEY[i], prefix)[y]
    if v is None or v == 0 or (prefix == 'PCR' and v > 1):
        return None
    return v * 100


def aqchart(title, prefix, fmt='{:.1f}'):
    return chart_ex(title, 'Company, Sunidhi Research', ['Bank', 'FY26', 'FY28E'], [[SHORT[i], aq(prefix, i, 2), aq(prefix, i, 4)] for i in range(9)],
                    bars(SHORT, [[aq(prefix, i, 2) for i in range(9)], [aq(prefix, i, 4) for i in range(9)]], ['FY26', 'FY28E'], fmt=fmt), full=False, xchart=('bar', [1, 2]), fmt='0.00')


place(aqchart('Gross NPA ratio (%)', 'GNPA'), aqchart('Net NPA ratio (%)', 'NNPA', '{:.1f}'))
place(aqchart('Provision coverage ratio (%)', 'PCR', '{:.0f}'), aqchart('Return on average assets (%)', 'ROAA', '{:.1f}'))
a = chart_ex('Capital adequacy and CET-1, Q2FY27 (%)', 'Company, Sunidhi Research', ['Bank', 'CRAR', 'CET-1'], [[SHORT[i], rv('CAR', i)[7], rv('CET 1', i)[7]] for i in range(9)],
             bars(SHORT, [[rv('CAR', i)[7] for i in range(9)], [rv('CET 1', i)[7] for i in range(9)]], ['CRAR', 'CET-1'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0.00')
b = chart_ex('Return on average equity (%)', 'Company, Sunidhi Research', ['Bank', 'FY26', 'FY28E'], [[SHORT[i], aq('ROAE', i, 2), aq('ROAE', i, 4)] for i in range(9)],
             bars(SHORT, [[aq('ROAE', i, 2) for i in range(9)], [aq('ROAE', i, 4) for i in range(9)]], ['FY26', 'FY28E'], fmt='{:.0f}'), full=False, xchart=('bar', [1, 2]), fmt='0.0')
place(a, b)
sub('Asset quality and capital', [
    'Gross and net NPA ratios have fallen steadily and provision coverage is high, so most of the legacy clean-up is done. The areas to watch are small-business and agriculture loans in drought-affected districts, and the fast growth in gold loans.',
    'Capital is comfortable at all nine banks. A 50bp rise in yields would reduce net worth by less than 2% at every bank through the AFS reserve, which leaves room both for growth and for the ECL transition.'])

# ================================================================ 8 valuation
chapter('Valuation and view')


def scatter(ax):
    for i in range(9):
        x, y = prow(KEY[i], 'ROAE')[4] * 100, SC[i][2]
        ax.scatter(x, y, color=RED, s=28)
        ax.annotate(SHORT[i], (x, y), fontsize=7, xytext=(3, 3), textcoords='offset points')
    ax.set_xlabel('RoE FY28E (%)')
    ax.set_ylabel('P/ABV FY28E (x)')


place(chart_ex('P/ABV against return on equity, FY28E', 'Company, Sunidhi Research', ['Bank', 'RoE FY28E (%)', 'P/ABV FY28E (x)'], [[SHORT[i], prow(KEY[i], 'ROAE')[4] * 100, SC[i][2]] for i in range(9)], scatter))
rows = [['Bank', 'P/ABV FY28E (x)', 'Core RoA FY27E (%)', 'Loan CAGR FY26-28E (%)', 'Base rate effect on FY28E PAT (%)', '+50bp loss, % of net worth', 'Weighted score', 'Screen rank']]
for r in sorted(SC, key=lambda r: r[16]):
    rows.append([r[0], f2(r[2]), pc(r[4], 2), pc(r[6]), sg(r[7] * 100), pc(r[9]), f1(r[15]), str(r[16])])
table_ex('Comparison screen', 'Sunidhi Research. Weights: valuation 30, core RoA 30, loan growth 20, rate benefit 10, bond risk 10', rows, [4.6] + [1.94] * 7, size=8)
sub('Our view', [
    f'**State Bank of India: Outperform, target price ₹{SBI_TP:,}.** The bank has the widest franchise and surplus government securities of ₹3.5-3.7tn, which limits pressure to raise deposit rates. Our target is based on 1.4x FY28E ABV plus the value of subsidiaries. It ranks last on the screen, which compares standalone banks and gives no value to subsidiaries; this is the main reason the screen and our rating differ. It also has the smallest base-case margin benefit in FY28E.',
    '**The other PSU banks are not rated.** The comments below describe how each is placed on the theme.'])
views = {
    'Union Bank of India': 'Ranks first on the screen. Core RoA about 1.2%, loan growth about 16% a year, margin up 6bp in Q2 and the smallest marked bond loss against net worth. Risk: low CASA of about 35%.',
    'Central Bank of India': 'Cheapest on P/ABV (about 0.6x FY28E) with high repo-linked share and CASA, so the largest base-case benefit to PAT. Risk: lower core RoA and the largest bond loss against net worth.',
    'Bank of India': 'Low valuation (about 0.8x) and 66% of loans on external benchmarks, the highest of the nine. Risk: CASA has slipped and deposit cost rose 16bp in Q2.',
    'Bank of Maharashtra': 'Highest margin, core RoA about 2% and the fastest loan growth. Much of this is already in a valuation of about 1.6x.',
    'Canara Bank': 'Good base-case benefit but the lowest CASA and one of the lowest margins, which makes it the most exposed in the stress case along with State Bank of India.',
    'Indian Bank': 'Strong margin, high coverage and RoE near 17%; valuation of about 1.3x leaves less room.',
    'Bank of Baroda': 'Reasonable valuation (about 0.8x) but core RoA is the lowest and the MCLR share is high, so margin gain comes later.',
    'Punjab National Bank': 'More than half of loans repo-linked and asset quality much improved; slower loan growth and a large AFS book hold the rank down.'}
table_ex('Bank-wise positioning on the theme', 'Company, Sunidhi Research', [['Bank', 'How it is placed']] + [[k, v] for k, v in views.items()], [4.4, 13.8], size=8.5, wrap_left=True)
sub('Common views, tested against our work')
claims = [r for r in W['Summary'] if r and r[0] and str(r[0]).startswith(('Union Bank preferred', 'PSBs see faster', 'Bond MTM has', 'Faster loan than'))]
rows = [['Market view', 'Our verdict', 'Evidence']]
for r in claims:
    v = [x for x in r if x]
    rows.append(v[:3])
table_ex('Market views and what our numbers show', 'Sunidhi Research', rows, [4.6, 2.8, 10.8], size=8, wrap_left=True)
sub('What would change our view')
bullets(['**Positive:** further repo hikes without a matching rise in deposit rates; liquidity staying easy; FCNR(B) money replacing bulk deposits; bond yields falling back.',
         '**Negative:** a sharp rise in bulk and term-deposit rates; savings money moving into term deposits; slower loan growth as lending rates rise; slippages in small-business, agriculture or unsecured loans; higher bond yields at 31 March 2027 raising the one-time ECL mark.',
         '**Policy:** any change in MCLR or external-benchmark reset rules, or in the treatment of HTM at the ECL transition.'])

# ================================================================ 9 workings
chapter('Workings and assumptions')
para('This section sets out how every number in the theme is built, so that the reader can test or change it. All working is done in Rs crore in the supporting workbook and shown here in ₹ bn. The estimates are standalone.')
sub('Step 1: starting point')
bullets(['**Reported data:** Q2FY27 investor presentations, results and earnings calls of the nine banks; RBI data on lending and deposit rates, credit, deposits and sectoral deployment; our quarterly bank review.',
         '**Estimates:** our model of each bank (FY26 actual, FY27E and FY28E), read on 8 December 2026. They are taken to include the 25bp hike of October 2026 but not the 50bp hike of December. If a model already assumes part of the December move, the rate effect is overstated for that bank.',
         '**History:** FY21-FY25 totals come from our PSU comparison file; FY26-FY28E from the bank models.'])
sub('Step 2: loan mix and funding mix')
rows = [['Bank', 'CASA (domestic, %)', 'Domestic loans (%)', 'Repo / EBLR (%)', 'T-bill (%)', 'MCLR (%)', 'Fixed and other (%)', 'FCNR(B) (US$ bn)', 'Domestic funding (%)']]
for r in INP:
    rows.append([r[0], pc(r[1]), pc(r[2], 0), pc(r[3], 0), pc(r[4], 0), pc(r[5], 0), pc(r[6], 0), f2(r[7]), pc(r[15], 0)])
table_ex('Inputs by bank', 'Company, Sunidhi Research. Benchmark mix is fully disclosed for SBI, Bank of India and Indian Bank; for others the repo-linked share is disclosed and the rest is partly assumed', rows, [4.2] + [1.75] * 8, size=7.5)
AS = [r for r in W['Inputs'][17:34] if r and isinstance(r[1], (int, float))]


def afmt(label, v):
    if 'bp)' in label:
        return f'{v:.0f}bp'
    return f'{v * 100:.0f}%'


table_ex('Scenario assumptions', 'Sunidhi Research', [['Assumption', 'Upside', 'Base', 'Stress']] + [[r[0], afmt(r[0], r[1]), afmt(r[0], r[2]), afmt(r[0], r[3])] for r in AS], [11.2, 2.3, 2.3, 2.3], size=8)
para('**General assumptions:** tax rate 25.17%; ₹95 per US dollar for FCNR(B); current account deposits 6% of total deposits; interest-earning assets 93% of total assets; other liabilities 3% of total assets (used to derive borrowings). The December hike applies to 32% of FY27 (about four months) and the assumed February hike to 15%.')
sub('Step 3: the net interest income formula')
table([['Item', 'Calculation'],
       ['A. Extra loan interest', 'Average advances × domestic share × (repo share × pass-through + T-bill share × pass-through + MCLR share × pass-through for the year) × effective hike'],
       ['B. Extra deposit cost', 'Average deposits × domestic share × [term-deposit share × share repriced × (pass-through × effective hike + competitive cost) + savings share × savings pass-through × effective hike]'],
       ['Term-deposit share', '1 − CASA ratio − FCNR(B) share of deposits'],
       ['C. Extra borrowing cost', 'Borrowings × domestic share × share repriced × effective hike; borrowings = average total assets × 97% − average deposits − average net worth'],
       ['Effective hike', 'FY27E: 50bp × 32% + February hike × 15%. FY28E: the full hikes'],
       ['Change in NII', 'A − B − C'],
       ['NIM effect (bp)', 'Change in NII ÷ (average total assets × 93%)'],
       ['Change in PAT', 'Change in NII × (1 − tax rate)']], [4.2, 14.0], size=8.5, wrap_left=True)
m = MD['State Bank of India']
avg = lambda g, a, b: (m[col(g, a)] + m[col(g, b)]) / 2
inp = INP[0]
adv = avg(5, 0, 1)
dep = avg(6, 0, 1)
ta = avg(8, 0, 1)
nw = avg(9, 0, 1)
mix = inp[3] + inp[4] + inp[5] * 0.10
hk = 50 * 0.32 + 25 * 0.15
fc = inp[7] * 95 * 100 / m[col(6, 1)]
td = 1 - inp[1] - fc
dbp = td * 0.15 * (0.8 * hk + 5)
A = adv * inp[2] * mix * hk / 1e4
Bv = dep * inp[15] * dbp / 1e4
borr = ta * 0.97 - dep - nw
C = borr * inp[15] * 0.4 * hk / 1e4
assert abs((A - Bv - C) - S27[0][4]) < 2, (A - Bv - C, S27[0][4])
rows = [['Line', 'Working', '₹ bn'],
        ['Effective hike', '50 × 32% + 25 × 15%', f'{hk:.2f}bp'],
        ['Average advances FY26 and FY27E', '', f0(bn(adv))],
        ['Loan share that reprices', f'{inp[3] * 100:.0f}% repo + {inp[4] * 100:.0f}% T-bill + {inp[5] * 100:.0f}% MCLR × 10%', f'{mix * 100:.1f}%'],
        ['A. Extra loan interest', f'advances × {inp[2] * 100:.0f}% domestic × {mix * 100:.1f}% × {hk:.2f}bp', f1(bn(A))],
        ['Average deposits', '', f0(bn(dep))],
        ['Term-deposit share', f'1 − {inp[1] * 100:.1f}% CASA − {fc * 100:.1f}% FCNR(B)', f'{td * 100:.1f}%'],
        ['B. Extra deposit cost', f'deposits × {inp[15] * 100:.1f}% × {td * 100:.1f}% × 15% × (80% × {hk:.2f} + 5)bp', f1(bn(Bv))],
        ['Borrowings', 'total assets × 97% − deposits − net worth', f0(bn(borr))],
        ['C. Extra borrowing cost', f'borrowings × {inp[15] * 100:.1f}% × 40% × {hk:.2f}bp', f1(bn(C))],
        ['Change in NII', 'A − B − C', f1(bn(A - Bv - C))],
        ['NIM effect', 'change in NII ÷ (average assets × 93%)', f'{S27[0][5]:+.1f}bp'],
        ['Change in PAT', f'change in NII × (1 − 25.17%); {S27[0][7] * 100:+.1f}% of model PAT', f1(bn(S27[0][6]))]]
table_ex('Worked example: State Bank of India, base case FY27E', 'Sunidhi Research', rows, [5.0, 10.4, 2.8], size=8)
sub('Step 4: treasury')
bullets(['**Reported gains** are profit on sale and revaluation of investments from each bank’s results. Bank of Baroda and Union Bank report a treasury income line that may include foreign exchange.',
         '**Core gains** remove identified stake-sale gains. **H2 implied by model** is the FY27E model figure less first-half gains that the model includes.',
         f'**At risk** is the amount by which the model’s second half exceeds twice the Q2FY27 core figure, after tax: ₹{bn(tr[20]):.0f}bn. If instead the second half matches the whole first half, the amount is only ₹{bn(tr[15]):.0f}bn.'])
sub('Step 5: bond-price sensitivity')
para('Loss = book value × modified duration × rise in yield. It is applied separately to AFS (taken to reserve), FVTPL (taken to profit and loss) and HTM (economic only), and a parallel move in the yield curve is assumed.')
rows = [['Book (SBI)', 'Size (₹ bn)', 'Modified duration', 'Yield move', 'Loss (₹ bn)']]
for lab, bi, di, r_ in [('AFS', 9, 11, 1), ('FVTPL', 10, 12, 2), ('HTM', 8, 13, 3)]:
    loss = inp[bi] * inp[di] * 0.005
    assert abs(loss + BM[50][0][r_]) < 2
    rows.append([lab, f0(bn(inp[bi])), f2(inp[di]), '+50bp', f1(bn(loss))])
table_ex('Worked example: +50bp on State Bank of India', 'Company, Sunidhi Research', rows, [5, 3.3, 3.3, 3.3, 3.3], size=8.5)
bt = [r for r in W['Bond_MTM'] if r and isinstance(r[0], str) and (' - AFS' in r[0] or ' - FVTPL' in r[0])]
table_ex('Back-test: Q2FY27 yield rise of about 44bp', 'Company earnings calls, Sunidhi Research',
         [['Bank and book', 'Our estimate (₹ bn)', 'Disclosed (₹ bn)', 'What was disclosed']] + [[r[0], f1(bn(r[1])), f1(bn(r[2])), r[3]] for r in bt], [3.6, 2.6, 2.4, 9.6], size=8, wrap_left=True)
sub('Step 6: comparison screen')
para('Each bank is ranked on five measures: P/ABV FY28E (lower is better, weight 30), core RoA FY27E, which excludes after-tax treasury gains (30), loan growth FY26-28E (20), base-case rate benefit to FY28E PAT (10) and the after-tax marked bond loss from a 50bp rise against net worth (10). The weighted rank gives the score; lower is better. The weights are our choice and change the order.')
sub('Limits of the work')
bullets(['The sensitivity does not model loan-volume effects, movement from CASA to term deposits, deposit-rate changes made before December, or slower loan growth at higher rates.',
         'Loan benchmark mix is partly assumed for six banks. Central Bank of India’s FCNR(B) amount, Canara Bank’s FVTPL and HTM durations and most HTM durations are assumed. Canara’s AFS duration is derived from its disclosed Q2 loss.',
         'FVTPL books include some equity and security receipts that do not move with government bond yields, so that loss is likely to be an upper estimate.',
         'Ratio definitions follow each bank model and can differ from reported figures (for example, Bank of Baroda’s cost of deposits); the Bank of India model has no cost of deposits line.',
         'The Canara Bank model does not carry slippage and coverage estimates for FY27E-FY28E (shown as n.a.) and its FY27E profit falls on a higher credit cost. Coverage above 100% in historical data is also shown as n.a.',
         'The one-time ECL mark on the HTM book is not computed.'])

# ================================================================ 10 bank financials
chapter('Bank-wise financial summary')
para('Standalone, year ending 31 March. ₹ bn unless stated; ratios in %. FY24-FY26 actual, FY27E-FY28E our estimates (before the 4 December hike). P/E, P/BV and P/ABV are on the price shown.', size=9)
SPEC1 = [('Profit and loss (₹ bn)', [('Interest earned', 'Interest Earned', 'm'), ('Interest expended', 'Interest Expended', 'm'), ('Net interest income', 'Net interest income', 'M'), ('Non-interest income', 'Non-interest income', 'm'), ('Net total income', 'Net total income', 'm'),
                                     ('Operating expenses', 'Operating expenses', 'm'), ('Pre-provision profit', 'Pre- provisioning', 'M'), ('Provisions and contingencies', 'Provision & Contingency', 'm'), ('Profit before tax', 'PBT', 'm'), ('Tax', 'Tax', 'm'), ('Net profit', 'PAT', 'M')]),
         ('Balance sheet (₹ bn)', [('Equity capital', 'Equity Capital', 'm'), ('Reserves', 'Reserves', 'm'), ('Net worth', 'Networth', 'M'), ('Deposits', 'Deposits', 'm'), ('Borrowings', 'Borrowings', 'm'), ('Other liabilities and provisions', 'Other Liabilities', 'm'), ('Total liabilities', 'Total Liabilities', 'M'),
                                   ('Cash with RBI', 'Cash', 'm'), ('Balances with banks and call money', 'Balances with Banks', 'm'), ('Investments', 'Investments', 'm'), ('Advances', 'Advances', 'm'), ('Fixed assets', 'Fixed Assets', 'm'), ('Other assets', 'Other Assets', 'm'), ('Total assets', 'Total Assets', 'M')]),
         ('Growth (% yoy)', [('Net interest income', 'Net interest income', 'g'), ('Non-interest income', 'Non-interest income', 'g'), ('Pre-provision profit', 'Pre- provisioning', 'g'), ('Net profit', 'PAT', 'g'), ('Advances', 'Advances', 'g'), ('Deposits', 'Deposits', 'g')]),
         ('Asset quality (%)', [('Gross NPA', 'GNPA', 'q'), ('Net NPA', 'NNPA', 'q'), ('Slippage ratio', 'Slippage', 'q'), ('Provision coverage', 'PCR', 'q'), ('Credit cost', 'Credit Costs', 'q')])]
SPEC2 = [('Yields and costs (%)', [('Yield on advances', 'Yield on advances', 'p'), ('Yield on investments', 'Yield on investments', 'p'), ('Cost of deposits', 'Cost of deposits', 'p'), ('Cost of funds', 'Cost of funds', 'p'), ('Net interest margin', 'Net int margin', 'p')]),
         ('Operating indicators (%)', [('Cost to income', 'Cost to income', 'p'), ('CASA ratio', 'CASA ratio', 'p'), ('Other income / total income', 'Other income / Total', 'p')]),
         ('Capital (%)', [('Capital adequacy ratio', 'CAR (%)', 'p'), ('Tier 1', 'Tier 1', 'p'), ('Risk-weighted assets / total assets', 'Risk weighted', 'p')]),
         ('Per share and valuation', [('EPS (₹)', 'EPS (Rs)', 'e'), ('Book value per share (₹)', 'Book value', 'e'), ('Adjusted book value per share (₹)', 'Adj book value', 'e'), ('P/E (x)', 'EPS (Rs)', 'pe'), ('P/BV (x)', 'Book value', 'pe'), ('P/ABV (x)', 'Adj book value', 'pe'), ('Return on average assets (%)', 'ROAA', 'p'), ('Return on average equity (%)', 'ROAE', 'p')]),
         ('DuPont (% of average assets)', [('Net interest income', 'Net Interest Income', 'd'), ('Other income', 'Other Income', 'd'), ('Less: operating expenses', 'Less: Operating', 'd'), ('Less: provisions', 'Less: Provisions', 'd'), ('Less: tax', 'Less: Tax', 'd'), ('Return on assets', 'RoA', 'd'), ('Leverage (x)', 'Leverage', 'e1'), ('Return on equity', 'RoE', 'd')])]
SECH = {'g': 'Growth matrix', 'd': 'Du pont'}
fx = xb.create_sheet('Bank_Financials')
fx.column_dimensions['A'].width = 36


def bank_rows(i, k, spec):
    div = P[k]['div']
    out, bold = [['Year ending 31 March', 'FY24', 'FY25', 'FY26', 'FY27E', 'FY28E']], []
    for title, items in spec:
        out.append([title, '', '', '', '', ''])
        bold.append(len(out) - 1)
        for lab, key, typ in items:
            if typ == 'g':
                v = prow(k, key, 'Growth')
            elif typ in ('m', 'M'):
                v = prow(k, key)
            elif typ in ('d', 'e1'):
                v = prow(k, key, 'Du pont')
                if all(x is None for x in v):
                    v = prow(k, key)
            else:
                v = prow(k, key)
            cells = []
            for y, x in enumerate(v):
                if x is None:
                    cells.append('n.a.')
                elif typ in ('m', 'M'):
                    cells.append(f0(x / div) if abs(x / div) >= 100 else f1(x / div))
                elif typ == 'q':
                    cells.append('n.a.' if x == 0 or (key == 'PCR' and x > 1) else f2(x * 100))
                elif typ in ('p', 'd', 'g'):
                    cells.append(f2(x * 100) if typ != 'g' else f1(x * 100))
                elif typ == 'e':
                    cells.append(f1(x))
                elif typ == 'e1':
                    cells.append('n.a.' if key == 'Leverage' and x == 0 else f1(x))
                elif typ == 'pe':
                    cells.append(f2(INP[i][14] / x) if x else 'n.a.')
            if key in ('Balances with Banks', 'Cost of deposits') and all(c == 'n.a.' for c in cells):
                continue
            out.append([lab] + cells)
            if typ == 'M':
                bold.append(len(out) - 1)
    return out, bold


for i, k in enumerate(KEY):
    for pg, spec in enumerate((SPEC1, SPEC2)):
        rows, bold = bank_rows(i, k, spec)
        hp = para(f'{BANKS[i]}  |  CMP ₹{INP[i][14]:,.0f}  |  {"Outperform, target ₹1,257" if i == 0 else "NR"}' + ('' if pg == 0 else '  (continued)'), size=11, bold=True, color='8B1E1E', justify=False, after=3, keep=True)
        if pg or i:
            hp.paragraph_format.page_break_before = True
        table(rows, [7.2] + [2.2] * 5, size=8, bold_rows=tuple(bold), keep=False)
        src('Company, Sunidhi Research')
        fx.append([BANKS[i]] + ([] if pg == 0 else ['(continued)']))
        fx.cell(fx.max_row, 1).font = XF(bold=True, color='8B1E1E')
        for j, r in enumerate(rows):
            vals = []
            for x in r:
                s = x.replace(',', '')
                if re.fullmatch(r'\(\d+(\.\d+)?\)', s):
                    s = '-' + s[1:-1]
                vals.append(float(s) if re.fullmatch(r'-?\d+(\.\d+)?', s) else x)
            fx.append(vals)
            if j == 0 or j in bold:
                for c in fx[fx.max_row]:
                    c.font = XF(bold=True)
                    c.fill = HFILL
        fx.append([])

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
lines_ = [x.strip() for x in tail.split('\n')]
for ln in lines_:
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
    txt = c[0].text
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
nt.append(['Sources, method and limits of the underlying working (full formulas are live in PSB NIM and Treasury Analysis Q2FY27.xlsx)'])
nt['A1'].font = XF(bold=True)
for r in W['Notes']:
    if r and r[0] and str(r[0])[:1].isdigit():
        nt.append([r[0]])
        nt.cell(nt.max_row, 1).alignment = Alignment(wrap_text=True)
xb.save(OUT + 'PSU Thematic Report_Data and Charts.xlsx')
print('exhibits', EXN[0])
