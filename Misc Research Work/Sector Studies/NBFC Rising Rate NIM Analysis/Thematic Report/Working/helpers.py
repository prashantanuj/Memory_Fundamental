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
    fig, ax = plt.subplots(figsize=(7.1, globals().get('FULLH', 2.7)) if full else (3.5, 2.35), dpi=220)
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
            elif value_labels and len(labels) * k <= 40:
                for x, y, raw in zip(xs, v, s):
                    if raw is not None:
                        ax.text(x, y, '0' if fmt.format(raw) == '-0' else fmt.format(raw), ha='center', va='bottom' if y >= 0 else 'top', fontsize=5.2 if len(labels) * k > 24 else 5.8 if len(labels) * k > 12 else 7)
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

def header_footer():
    h = sec.header
    t = h.add_table(rows=1, cols=2, width=Cm(CW))
    borders(t)
    a, b = t.rows[0].cells
    a.width, b.width = Cm(6), Cm(CW - 6)
    a.paragraphs[0].add_run().add_picture(S + '/mark.png', height=Cm(0.85))
    p = b.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rich(p, 'NBFC Sector Update', 11, bold=True)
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
