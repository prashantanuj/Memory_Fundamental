import openpyxl
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION

D = r"D:\AI Work\Misc Research Work\Holding Companies\Cholamandalam Financial Holdings Ltd"
wb = openpyxl.load_workbook(D + r"\Cholamandalam Financial Holdings - Holdco Model.xlsx", data_only=True)
S, SO, LT, CM = wb["Summary"], wb["SOTP"], wb["Look-through"], wb["Chola MS"]
yrs = ["FY26A", "FY27E", "FY28E", "FY29E", "FY30E"]
cols = "CDEFG"
lt = lambda r: [LT[f"{c}{r}"].value for c in cols]

def rgb(h): return RGBColor.from_string(h)
NAVY, TEAL, AMBER, LIGHT, GREY, RED, WHITE, INK = "0B2A3C", "1B7F79", "E0A526", "F1F5F6", "5F6B73", "B5483A", "FFFFFF", "1E2A32"
HEAD, BODY = "Cambria", "Calibri"

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
blank = prs.slide_layouts[6]
SRC = "Source: Company filings (annual report FY26, Q1/Q2FY27 results), in-house CFHL holdco model. Prices: CFHL Rs 1,400.70 (17-Dec-2026), CIFC Rs 1,729.40 (22-Dec-2026)."
page = [0]

def box(sl, x, y, w, h, fill=None, shape=MSO_SHAPE.RECTANGLE, line=None, name=None):
    s = sl.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill: s.fill.solid(); s.fill.fore_color.rgb = rgb(fill)
    else: s.fill.background()
    if line: s.line.color.rgb = rgb(line); s.line.width = Pt(1)
    else: s.line.fill.background()
    s.shadow.inherit = False
    if name: s.name = name
    return s

def text(sl, x, y, w, h, runs, size=14, color=INK, bold=False, font=BODY, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, name=None, space=0):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    paras = runs if isinstance(runs, list) else [runs]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        if space: para.space_after = Pt(space)
        parts = p if isinstance(p, list) else [(p, {})]
        for t, o in parts:
            r = para.add_run(); r.text = t
            r.font.size = Pt(o.get("size", size)); r.font.bold = o.get("bold", bold)
            r.font.name = o.get("font", font); r.font.color.rgb = rgb(o.get("color", color))
    if name: tb.name = name
    return tb

def slide(title, notes, dark=False):
    sl = prs.slides.add_slide(blank)
    page[0] += 1
    bg = sl.background.fill; bg.solid(); bg.fore_color.rgb = rgb(NAVY if dark else WHITE)
    if title:
        text(sl, 0.6, 0.4, 12.1, 1.0, title, size=28, bold=True, font=HEAD, color=WHITE if dark else NAVY,
             anchor=MSO_ANCHOR.TOP, name="Title")
    if not dark:
        text(sl, 0.6, 7.0, 11.4, 0.3, SRC, size=10, color=GREY, name="Source")
        text(sl, 12.2, 7.0, 0.5, 0.3, str(page[0]), size=10, color=GREY, align=PP_ALIGN.RIGHT, name="Page")
    sl.notes_slide.notes_text_frame.text = notes
    return sl

def bullets(sl, x, y, w, h, items, size=16, color=INK, gap=10):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, it in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(gap)
        head, body = it if isinstance(it, tuple) else (None, it)
        if head:
            r = p.add_run(); r.text = head + " "; r.font.bold = True
            r.font.size = Pt(size); r.font.name = BODY; r.font.color.rgb = rgb(NAVY if color == INK else color)
        r = p.add_run(); r.text = body; r.font.size = Pt(size); r.font.name = BODY; r.font.color.rgb = rgb(color)
    return tb

def stat(sl, x, y, w, h, big, label, fill=LIGHT, bigc=NAVY, labc=GREY, bigsize=36):
    box(sl, x, y, w, h, fill, MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.08
    text(sl, x + 0.2, y + 0.18, w - 0.4, h * 0.5, big, size=bigsize, bold=True, font=HEAD, color=bigc)
    text(sl, x + 0.2, y + h * 0.62, w - 0.4, h * 0.34, label, size=13, color=labc)

def table(sl, x, y, w, rows, colw, rowh=0.42, size=13, header=NAVY, bold_rows=(), hl_cells=None, first_left=True, left_cols=(0,)):
    t = sl.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(rowh * len(rows))).table
    tblPr = t._tbl.tblPr
    tblPr.set("bandRow", "0"); tblPr.set("firstRow", "0")
    for i, cw in enumerate(colw): t.columns[i].width = Inches(cw)
    for r, row in enumerate(rows):
        t.rows[r].height = Inches(rowh)
        for c, v in enumerate(row):
            cell = t.cell(r, c); cell.margin_left = cell.margin_right = Inches(0.1)
            cell.margin_top = cell.margin_bottom = Inches(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]; p.alignment = PP_ALIGN.LEFT if (c in left_cols and first_left) else PP_ALIGN.RIGHT
            run = p.add_run(); run.text = str(v); run.font.size = Pt(size); run.font.name = BODY
            cell.fill.solid()
            if r == 0:
                cell.fill.fore_color.rgb = rgb(header); run.font.color.rgb = rgb(WHITE); run.font.bold = True
            else:
                cell.fill.fore_color.rgb = rgb(LIGHT if r % 2 == 0 else WHITE)
                run.font.color.rgb = rgb(INK); run.font.bold = r in bold_rows
            if hl_cells and (r, c) in hl_cells:
                cell.fill.fore_color.rgb = rgb(hl_cells[(r, c)][0]); run.font.color.rgb = rgb(hl_cells[(r, c)][1]); run.font.bold = True
    return t

def style_chart(ch, legend=False, size=12):
    ch.font.size = Pt(size); ch.font.name = BODY; ch.font.color.rgb = rgb(GREY)
    ch.has_legend = legend
    if legend:
        ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(size)
    try:
        ch.value_axis.major_gridlines.format.line.color.rgb = rgb("DDE3E6")
        ch.value_axis.format.line.fill.background()
        ch.value_axis.tick_labels.font.size = Pt(size)
        ch.category_axis.tick_labels.font.size = Pt(size)
        ch.category_axis.format.line.color.rgb = rgb("B8C2C7")
    except Exception: pass

def fmt(v, d=0): return f"{v:,.{d}f}"
cmp_, fv_b, fv_bear, fv_bull = SO["C28"].value, SO["C27"].value, SO["B27"].value, SO["D27"].value
nav, disc_mkt = SO["C25"].value, SO["E26"].value
mcap, cifc_mkt = SO["B34"].value, SO["B35"].value

# 1 Title
sl = slide(None, "Opening: CFHL is a listed way to own the Chola group's lending franchise at a steep discount. This deck sets out the structure, the look-through earnings, the sum-of-the-parts value and what could go wrong.", dark=True)
box(sl, 0.6, 2.35, 0.1, 1.9, AMBER) if False else None
text(sl, 0.8, 1.6, 11, 0.4, "INSTITUTIONAL INVESTMENT IDEA  |  NBFC HOLDING COMPANY  |  UNRATED", size=14, bold=True, color=AMBER)
text(sl, 0.8, 2.2, 11.4, 2.0, "Cholamandalam Financial Holdings", size=48, bold=True, font=HEAD, color=WHITE, name="Title")
text(sl, 0.8, 3.45, 11.4, 1.2, "Owning the Chola franchise at a 61% discount to its stake value", size=26, font=HEAD, color="CADCE3")
text(sl, 0.8, 5.2, 8, 0.9, ["NSE: CHOLAHLDNG  |  BSE: 504973", "Sector: Financial holding company  |  CMP Rs 1,400.70  |  December 2026"], size=15, color="CADCE3", space=4)
for i, (b, l) in enumerate([(f"Rs {fmt(fv_b)}", "Base fair value"), (f"+{(fv_b/cmp_-1)*100:.0f}%", "Upside to CMP")]):
    box(sl, 9.2 + i * 2, 5.0, 1.8, 1.2, "14384F", MSO_SHAPE.ROUNDED_RECTANGLE)
    text(sl, 9.3 + i * 2, 5.15, 1.6, 0.5, b, size=24, bold=True, font=HEAD, color=AMBER, align=PP_ALIGN.CENTER)
    text(sl, 9.3 + i * 2, 5.7, 1.6, 0.4, l, size=12, color="CADCE3", align=PP_ALIGN.CENTER)

# 2 Summary
sl = slide("The market values all of CFHL at 41% of what its CIFC stake alone is worth",
           "Key message: CFHL market cap is Rs 26,305 Cr; its 37.29 Cr CIFC shares are worth Rs 64,487 Cr at the CIFC market price. Base fair value applies a 50% holding discount to SOTP value, still below the 61% the market charges.")
for i, (b, l) in enumerate([(f"{disc_mkt*100:.0f}%", "Discount to SOTP value at market"),
                            (f"Rs {fmt(nav)}", "Base SOTP value per share"),
                            (f"Rs {fmt(fv_b)}", "Base fair value (50% discount)"),
                            (f"+{(fv_b/cmp_-1)*100:.0f}%", f"Base upside (bear {(fv_bear/cmp_-1)*100:.0f}%)")]):
    stat(sl, 0.6 + i * 3.08, 1.55, 2.88, 1.45, b, l, bigc=TEAL if i in (2,) else NAVY)
bullets(sl, 0.6, 3.45, 12.1, 3.4, [
    ("Pure-play access.", "96% of SOTP value is the 43.75% stake in Cholamandalam Investment & Finance (CIFC), consolidated under Ind AS 110. The other 4% is Chola MS General Insurance (60%)."),
    ("Earnings compound fast.", f"Look-through attributable PAT rises from Rs {fmt(lt(16)[0])} Cr (FY26A) to Rs {fmt(lt(16)[2])} Cr (FY28E), a {((lt(16)[2]/lt(16)[0])**0.5-1)*100:.0f}% two-year CAGR. EPS reaches Rs {lt(18)[2]:.0f} in FY28E."),
    ("The discount is the idea.", "Even a 50% holding discount, wider than most Indian holdcos, gives Rs 2,090. Each 5 points of discount moves value by about Rs 209 per share. That deducts about Rs 2,190 Cr borrowed to keep the 43.75% stake through CIFC's Rs 5,000 Cr QIP."),
    ("Risk is asymmetric.", f"Bear case (3.0x P/ABV on CIFC, 60% discount) is Rs {fmt(fv_bear)}, only {abs(fv_bear/cmp_-1)*100:.0f}% below CMP. Bull is Rs {fmt(fv_bull)}."),
], size=16, gap=12)

# 3 Structure
sl = slide("CFHL is a listed route into the Chola group's lending franchise",
           "CFHL is a CIC-ND-SI core investment company. It owns 37.29 Cr CIFC shares at cost Rs 1,010 Cr, 60% of Chola MS General Insurance at cost Rs 265 Cr and 49.5% of Chola MS Risk Services.")
box(sl, 4.3, 1.55, 4.7, 1.0, NAVY, MSO_SHAPE.ROUNDED_RECTANGLE)
text(sl, 4.3, 1.62, 4.7, 0.5, "Cholamandalam Financial Holdings", size=19, bold=True, font=HEAD, color=WHITE, align=PP_ALIGN.CENTER)
text(sl, 4.3, 2.08, 4.7, 0.4, "CIC-ND-SI  |  18.78 Cr shares  |  Mkt cap Rs 26,305 Cr", size=12, color="CADCE3", align=PP_ALIGN.CENTER)
kids = [(0.6, "Cholamandalam Investment & Finance", "43.75% (43.48% at Sep-26)", "Listed. Vehicle, home, SME and other lending. Stake worth Rs 64,487 Cr at market.", TEAL, "96% of SOTP value"),
        (4.75, "Chola MS General Insurance", "60%", "Unlisted JV with Mitsui Sumitomo. FY26 GWP Rs 9,110 Cr, PAT Rs 253 Cr.", AMBER, "4% of SOTP value"),
        (8.9, "Chola MS Risk Services / other", "49.5% / FVTOCI", "Risk Services at net worth Rs 28 Cr; strategic equity Rs 17 Cr; parent cash Rs 106 Cr.", GREY, "<1% of SOTP value")]
for x, n, p, d, c, tag in kids:
    ln = sl.shapes.add_connector(1, Inches(6.65), Inches(2.55), Inches(x + 1.9), Inches(3.35)); ln.line.color.rgb = rgb("9AA7AD"); ln.line.width = Pt(1.5)
    box(sl, x, 3.35, 3.85, 2.55, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.06
    box(sl, x + 0.25, 3.55, 0.45, 0.45, c, MSO_SHAPE.OVAL)
    text(sl, x + 0.85, 3.55, 2.8, 0.7, n, size=15, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    text(sl, x + 0.25, 4.3, 3.4, 0.35, p, size=16, bold=True, font=HEAD, color=c if c != GREY else INK)
    text(sl, x + 0.25, 4.7, 3.4, 0.9, d, size=13, color=INK)
    text(sl, x + 0.25, 5.45, 3.4, 0.3, tag, size=12, bold=True, color=GREY)
text(sl, 0.6, 6.2, 12.1, 0.6, "The promoter group controls CIFC, and CFHL's stake sits inside that control. Minority holders get a slice of the asset without a control premium.", size=15, color=NAVY, bold=True)

# 4 Discount
sl = slide("At CMP, the CIFC stake alone is worth 2.5x CFHL's entire market cap",
           f"Market cap Rs {fmt(mcap)} Cr versus CIFC stake Rs {fmt(cifc_mkt)} Cr. Implied value of everything else is negative Rs 38,182 Cr. Four causes of the discount are listed on the right.")
cd = CategoryChartData(); cd.categories = ["CFHL market cap", "CIFC stake at CIFC CMP", "Base SOTP value (all assets)"]
cd.add_series("Rs Cr", [mcap, cifc_mkt, SO["C24"].value])
gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(6.2), Inches(5.3), cd); ch = gf.chart
style_chart(ch); plot = ch.plots[0]; plot.gap_width = 60; plot.has_data_labels = True
plot.data_labels.number_format = '#,##0'; plot.data_labels.number_format_is_linked = False
plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END; plot.data_labels.font.size = Pt(14); plot.data_labels.font.bold = True
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
ch.has_title = True; ch.chart_title.text_frame.text = "Rs Crore"; ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
for i, c in enumerate([RED, TEAL, NAVY]):
    pt = plot.series[0].points[i]; pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(c)
text(sl, 7.2, 1.55, 5.5, 0.4, "Why the market charges 61%", size=20, bold=True, font=HEAD, color=NAVY)
bullets(sl, 7.2, 2.1, 5.5, 4.7, [
    ("One asset.", "96% of SOTP value is a single listed stock the market can price directly."),
    ("Thin cash return.", "Dividends from subsidiaries are a fixed Rs 74.6 Cr a year. CFHL DPS of Rs 1.30 is a 0.1% yield."),
    ("No control premium.", "The promoter group controls CIFC; CFHL minorities cannot sell or steer the block."),
    ("Weak second leg.", "Chola MS earned almost nothing in H1FY27 (PAT Rs 8 Cr) and is unlisted."),
], size=15, gap=12)

# 4b Mechanisms
sl = slide("Four mechanisms keep the discount in place, and the promoter group sets all of them",
           "Elaboration of the discount: (1) no control premium because the control block is not for sale; (2) a cheaper direct route since CIFC is listed; (3) cash leakage, Rs 74.6 Cr against Rs 2,289 Cr share of profit; (4) payout set by the promoter group: flat Rs 2 a share since FY2013. Closing the gap needs a merger or swap, or a higher payout; none is announced.")
mech = [("Nil", "No control premium", "CFHL's CIFC stake is part of the promoter group's control block. It is not for sale, so no takeover premium reaches CFHL minorities, who can neither sell nor steer it."),
        (f"Rs {SO['B36'].value:.2f}", "A cheaper direct route", "CIFC is listed. Re 1 of CIFC stake costs Rs 0.41 through CFHL; the gap is the price of an extra layer with no vote in CIFC."),
        (f"{LT['C22'].value*100:.0f}%", "Cash stays inside CIFC", f"CFHL receives a flat Rs 74.6 Cr a year against its Rs {fmt(LT['C8'].value)} Cr share of profit, a yield of about 0.3% on market cap. The promoter group sets the payout."),
        ("Rs 2", "Payout is not CFHL's call", "CIFC has paid a flat Rs 2 a share every year since FY2013 while its profit roughly doubled between FY23 and FY26. The promoter group decides any increase.")]
for i, (big, h, b) in enumerate(mech):
    x, y = 0.6 + (i % 2) * 6.15, 1.55 + (i // 2) * 2.55
    box(sl, x, y, 5.95, 2.35, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.06
    text(sl, x + 0.3, y + 0.2, 2.3, 0.8, big, size=26, bold=True, font=HEAD, color=TEAL, anchor=MSO_ANCHOR.MIDDLE)
    text(sl, x + 2.7, y + 0.2, 3.0, 0.8, h, size=17, bold=True, font=HEAD, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    text(sl, x + 0.3, y + 1.15, 5.4, 1.1, b, size=14, color=INK)
text(sl, 0.6, 6.65, 12.1, 0.3, "What would close the gap: a merger or swap collapsing the holding layer, or a higher CIFC payout. Neither is announced.", size=14, bold=True, color=NAVY)

# 5 Earnings
sl = slide("CIFC supplies nearly all of the profit, and attributable PAT more than doubles by FY30E",
           "Attributable PAT bridge: CFHL share of CIFC profit, plus 60% of Chola MS, plus parent contribution net of eliminated dividends. FY26A ties to reported Rs 2,441.29 Cr.")
cd = CategoryChartData(); cd.categories = yrs
cd.add_series("Share of CIFC profit", [round(v) for v in lt(8)])
cd.add_series("Share of Chola MS profit", [round(v) for v in lt(11)])
cd.add_series("Parent and other", [round(a + b) for a, b in zip(lt(14), lt(15))])
gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.6), Inches(1.5), Inches(7.6), Inches(5.3), cd); ch = gf.chart
style_chart(ch, legend=True); ch.plots[0].gap_width = 55; ch.plots[0].overlap = 100
for s, c in zip(ch.plots[0].series, [TEAL, AMBER, GREY]): s.format.fill.solid(); s.format.fill.fore_color.rgb = rgb(c)
s0 = ch.plots[0].series[0]; s0.data_labels.show_value = True; s0.data_labels.number_format = '#,##0'
s0.data_labels.number_format_is_linked = False; s0.data_labels.font.color.rgb = rgb(WHITE); s0.data_labels.font.size = Pt(12)
s0.data_labels.position = XL_LABEL_POSITION.CENTER
ch.value_axis.tick_labels.number_format = '#,##0'; ch.value_axis.tick_labels.number_format_is_linked = False
ch.has_title = True; ch.chart_title.text_frame.text = "Attributable PAT, Rs Crore"; ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
rows = [["Rs Crore", "FY26A", "FY27E", "FY28E", "FY30E"],
        ["Attributable PAT"] + [fmt(lt(16)[i]) for i in (0, 1, 2, 4)],
        ["EPS (Rs)"] + [f"{lt(18)[i]:.0f}" for i in (0, 1, 2, 4)],
        ["EPS growth"] + ["-"] + [f"{lt(19)[i]*100:.0f}%" for i in (1, 2, 4)],
        ["CIFC share of PAT"] + [f"{lt(20)[i]*100:.0f}%" for i in (0, 1, 2, 4)]]
table(sl, 8.5, 1.65, 4.25, rows, [1.65, 0.65, 0.65, 0.65, 0.65], rowh=0.5, size=12, bold_rows=(1,))
text(sl, 8.5, 4.5, 4.25, 2.3, [[("FY27E dip in Chola MS: ", {"bold": True, "color": NAVY}), ("PAT falls to Rs 52 Cr from Rs 253 Cr after a weak H1 (Rs 8 Cr). We rebuild it to Rs 588 Cr by FY30E as the combined ratio falls to 110.5%.", {})]], size=14)

# 6 CIFC engine
cifc = lt(5)
sl = slide("CIFC's profit is the engine: Rs 5,220 Cr in FY26A to Rs 12,887 Cr in FY30E",
           "CIFC forecasts come from the in-house CIFC model re-based on 25-Nov-2026. CFHL's stake is held constant at 43.75% through CIFC's QIP (about Rs 2,190 Cr pro-rata, debt-funded, deducted in SOTP value).")
cd = CategoryChartData(); cd.categories = yrs; cd.add_series("CIFC standalone PAT", [round(v) for v in cifc])
gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(7.4), Inches(5.3), cd); ch = gf.chart
style_chart(ch); p = ch.plots[0]; p.gap_width = 55; p.has_data_labels = True
p.data_labels.number_format = '#,##0'; p.data_labels.number_format_is_linked = False; p.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
p.data_labels.font.size = Pt(13); p.data_labels.font.bold = True
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
p.series[0].format.fill.solid(); p.series[0].format.fill.fore_color.rgb = rgb(TEAL)
ch.has_title = True; ch.chart_title.text_frame.text = "CIFC standalone PAT, Rs Crore"; ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
cg = (cifc[4] / cifc[0]) ** 0.25 - 1
stat(sl, 8.4, 1.55, 4.3, 1.4, f"{cg*100:.0f}%", "CIFC PAT CAGR, FY26A-FY30E")
stat(sl, 8.4, 3.15, 4.3, 1.4, f"{lt(6)[4]*100:.2f}%", "CFHL stake in CIFC, held constant FY26A-FY30E")
stat(sl, 8.4, 4.75, 4.3, 1.4, "3.8x", "P/ABV applied on CIFC FY28E ABV of Rs 525")

# 7 Chola MS
cm = CM
sl = slide("Chola MS is the swing factor, small in value but large in sentiment",
           "Chola MS PAT: FY26A 253, FY27E 52, FY28E 228, FY29E 408, FY30E 587 Cr. H1FY27 PAT Rs 8 Cr (Q1 +128, Q2 -120). H2FY27E PBT is a judgement input of Rs 60 Cr. FY28E-30E combined ratios of 115.0 / 112.5 / 110.5% are also judgement.")
ms = lt(9)
cd = CategoryChartData(); cd.categories = yrs; cd.add_series("Chola MS PAT (100%)", [round(v) for v in ms])
gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(6.8), Inches(5.3), cd); ch = gf.chart
style_chart(ch); p = ch.plots[0]; p.gap_width = 55; p.has_data_labels = True
p.data_labels.number_format = '#,##0'; p.data_labels.number_format_is_linked = False; p.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
p.data_labels.font.size = Pt(13); p.data_labels.font.bold = True
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
p.series[0].format.fill.solid(); p.series[0].format.fill.fore_color.rgb = rgb(AMBER)
ch.has_title = True; ch.chart_title.text_frame.text = "Chola MS General Insurance PAT, Rs Crore (100%)"; ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
bullets(sl, 7.8, 1.6, 4.9, 5.2, [
    ("FY26A base.", "GWP Rs 9,110 Cr, PBT Rs 342 Cr, PAT Rs 253 Cr."),
    ("H1FY27 reset.", "GWP Rs 4,618 Cr, PAT Rs 8 Cr (Q1 +128, Q2 -120). We assume H2FY27E PBT of Rs 60 Cr."),
    ("Recovery path.", "Combined ratio of 115.0% in FY28E, easing to 110.5% by FY30E."),
    ("Value at stake.", "At 1.8x P/B on FY27E net worth, the 60% stake is Rs 3,321 Cr, or Rs 177 per CFHL share."),
    ("Not priced in.", "The market ascribes nothing to this asset: implied value ex-CIFC is negative."),
], size=15, gap=11)

# 8 SOTP table
sl = slide("Sum-of-the-parts gives SOTP value of Rs 4,180 per share; a 50% discount yields Rs 2,090",
           "SOTP: CIFC stake on FY28E ABV at 3.0x/3.8x/4.5x; Chola MS 60% at 1.0x/1.8x/2.8x FY27E net worth; other holdings at book; holding discount 60/50/40%. Investee carrying cost is netted from the parent to avoid double counting.")
g = lambda r, c: SO[f"{c}{r}"].value
rows = [["Rs Crore unless stated", "Bear", "Base", "Bull"],
        ["CIFC P/ABV on FY28E (x)"] + [f"{g(6,c):.1f}x" for c in "BCD"],
        ["Value of CIFC stake"] + [fmt(g(9, c)) for c in "BCD"],
        ["Chola MS P/B on FY27E net worth (x)"] + [f"{g(13,c):.1f}x" for c in "BCD"],
        ["Value of 60% Chola MS stake"] + [fmt(g(15, c)) for c in "BCD"],
        ["Other holdings, less QIP take-up funding"] + [fmt(g(21, c)) for c in "BCD"],
        ["SOTP value"] + [fmt(g(24, c)) for c in "BCD"],
        ["SOTP value per share (Rs)"] + [fmt(g(25, c)) for c in "BCD"],
        ["Holding-company discount"] + [f"{g(26,c)*100:.0f}%" for c in "BCD"],
        ["Fair value per share (Rs)"] + [fmt(g(27, c)) for c in "BCD"],
        ["Upside / (downside) to CMP"] + [f"{g(29,c)*100:+.0f}%" for c in "BCD"]]
table(sl, 0.6, 1.5, 8.2, rows, [4.0, 1.4, 1.4, 1.4], rowh=0.46, size=14, bold_rows=(6, 7, 9),
      hl_cells={(9, 2): (TEAL, WHITE), (9, 1): (RED, WHITE), (9, 3): (NAVY, WHITE)})
stat(sl, 9.2, 1.5, 3.5, 1.5, f"Rs {fmt(fv_b)}", "Base fair value per share, 12-month view", bigc=TEAL)
stat(sl, 9.2, 3.2, 3.5, 1.5, f"{g(36,'B')*100:.0f}%", "CFHL market cap as % of CIFC stake value")
text(sl, 9.2, 5.0, 3.5, 1.8, "Base case still leaves an 11-point cushion: the market discount is 61% against our 50%.", size=15, bold=True, color=NAVY)

# 9 Sensitivity
sl = slide("Upside holds across the grid: only a 60% discount with a low CIFC multiple loses money",
           "Fair value per share by holding discount (rows) and CIFC P/ABV on FY28E (columns). CMP Rs 1,400.70. Cells below CMP are shaded red.")
hdr = ["Discount \\ CIFC P/ABV"] + [f"{SO[f'{c}42'].value:.1f}x" for c in "BCDEF"]
rows = [hdr]; hl = {}
for i, r in enumerate(range(43, 49), start=1):
    rows.append([f"{SO[f'A{r}'].value*100:.0f}%"] + [fmt(SO[f"{c}{r}"].value) for c in "BCDEF"])
    for j, c in enumerate("BCDEF", start=1):
        v = SO[f"{c}{r}"].value
        if v < cmp_: hl[(i, j)] = (RED, WHITE)
        elif abs(SO[f"A{r}"].value - 0.5) < 1e-9 and abs(SO[f"{c}42"].value - 3.8) < 1e-9: hl[(i, j)] = (NAVY, WHITE)
        elif v >= cmp_ * 1.5: hl[(i, j)] = ("CFE8E5", INK)
table(sl, 0.6, 1.6, 7.9, rows, [2.4, 1.1, 1.1, 1.1, 1.1, 1.1], rowh=0.55, size=15, hl_cells=hl)
bullets(sl, 9.0, 1.6, 3.7, 5, [
    ("Navy cell:", "base case, Rs 2,090."),
    ("Teal cells:", "50% or more above CMP."),
    ("Red cells:", "below CMP of Rs 1,401, only at a 60% discount with CIFC at 3.0x."),
    ("Rule of thumb:", "5 points of discount is about Rs 209; 0.4x of CIFC P/ABV is about Rs 216."),
], size=15, gap=12)

# 10 Trajectory
nt = [SO[f"{c}64"].value for c in "BCDEF"]; fvt = [SO[f"{c}65"].value for c in "BCDEF"]
sl = slide("SOTP value per share compounds at 24% a year, so the fair value moves up even if the discount stays",
           "SOTP value per share at base multiples applied to each year's ABV. Fair value at base 50% discount. SOTP value CAGR FY26A-FY30E is 24%. Illustrates compounding, not a price target for each year.")
cd = CategoryChartData(); cd.categories = yrs
cd.add_series("SOTP value per share", [round(v) for v in nt]); cd.add_series("Fair value at 50% discount", [round(v) for v in fvt])
gf = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(8.0), Inches(5.3), cd); ch = gf.chart
style_chart(ch, legend=True); p = ch.plots[0]; p.gap_width = 60; p.overlap = -5; p.has_data_labels = True
p.data_labels.number_format = '#,##0'; p.data_labels.number_format_is_linked = False; p.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
p.data_labels.font.size = Pt(12)
for s, c in zip(p.series, [NAVY, TEAL]): s.format.fill.solid(); s.format.fill.fore_color.rgb = rgb(c)
ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
stat(sl, 9.0, 1.55, 3.7, 1.4, "24%", "SOTP value per share CAGR, FY26A-FY30E")
stat(sl, 9.0, 3.15, 3.7, 1.4, "Rs 1,401", "CMP is only 9% above FY26A fair value of Rs 1,286", bigc=RED, bigsize=32)
text(sl, 9.0, 4.85, 3.7, 1.9, "At today's price, buyers pay roughly FY26A fair value for a business whose SOTP value is expected to be 2.4x larger by FY30E.", size=14, color=INK)

# 11 Peers
sl = slide("CFHL's discount is wider than comparable holding companies",
           "Peer discounts for Bajaj Holdings are public commentary, not recomputed from filings. Tata Investment and Jio Financial discounts not computed. Treat the peer column as indicative.")
rows = [["Holding company", "Main holdings", "Control", "Discount to SOTP value"],
        ["CFHL", "CIFC 43.75% (listed), Chola MS 60%", "De-facto control", "61% (computed)"],
        ["Bajaj Holdings & Investment", "Bajaj Auto, Bajaj Finserv, Maharashtra Scooters", "Promoter group", "~25-35% recent"],
        ["Tata Investment Corporation", "Tata-group and other portfolio", "Minority stakes", "Not computed"],
        ["Jio Financial Services", "Operating lender and insurer, JVs", "Controlling, operating", "Not comparable"],
        ["Bajaj Finserv", "Bajaj Finance 51%, insurers 74%", "Controlling", "Trades at a premium"]]
table(sl, 0.6, 1.55, 12.1, rows, [3.0, 4.5, 2.2, 2.4], rowh=0.55, size=14, left_cols=(0,1,2,3), hl_cells={(1, 0): (NAVY, WHITE), (1, 1): (NAVY, WHITE), (1, 2): (NAVY, WHITE), (1, 3): (NAVY, WHITE)})
bullets(sl, 0.6, 5.1, 12.1, 1.8, [
    ("Narrowing is plausible, not assumed.", "A 50% base discount sits within the ~49-52% range reported for Bajaj Holdings in FY24-25, and well above its recent ~25-35%."),
    ("Catalysts:", "a higher payout from CIFC and Chola MS, a Chola MS profit recovery, or any simplification of the group structure (none announced)."),
], size=15, gap=8)

# 12 Risks
sl = slide("Risks: the discount can persist, and Chola MS can disappoint",
           "Key risks and what we do about them. The bear case of Rs 1,294 combines a 3.0x CIFC multiple with a 60% discount.")
risks = [("Discount persists or widens", "Cash return is only Rs 74.6 Cr a year. At a 60% discount the base case value falls to Rs 1,672.", f"Bear case Rs {fmt(fv_bear)}"),
         ("CIFC de-rating", "SOTP value is 96% CIFC. Each 0.4x of P/ABV moves fair value by about Rs 216.", "Track CIFC asset quality and RoA"),
         ("Chola MS recovery slips", "FY27E PAT Rs 52 Cr rests on H2 PBT of Rs 60 Cr. A slower fix lowers FY28E-30E estimates.", "Stake is 4% of SOTP value"),
         ("Stake and governance", "CIFC's Rs 5,000 Cr QIP is matched pro-rata: about Rs 2,190 Cr of CFHL borrowing at 8.5%, costing about Rs 186 Cr a year and turning parent PAT negative from FY28E.", "Participation not confirmed; deducted in SOTP")]
for i, (h, b, mit) in enumerate(risks):
    x, y = 0.6 + (i % 2) * 6.15, 1.55 + (i // 2) * 2.6
    box(sl, x, y, 5.95, 2.4, LIGHT, MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = 0.06
    box(sl, x + 0.25, y + 0.25, 0.45, 0.45, RED if i == 0 else AMBER, MSO_SHAPE.OVAL)
    text(sl, x + 0.25, y + 0.25, 0.45, 0.45, str(i + 1), size=16, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    text(sl, x + 0.9, y + 0.25, 4.8, 0.45, h, size=17, bold=True, font=HEAD, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    text(sl, x + 0.25, y + 0.9, 5.45, 0.95, b, size=14, color=INK)
    text(sl, x + 0.25, y + 1.9, 5.45, 0.35, ("Mitigant: " if i != 3 else "Assumption: ") + mit, size=13, bold=True, color=TEAL)

# 13 Conclusion (dark)
sl = slide("Investment case in brief", "Close: three points and the next steps. Rating is left open: the model assigns none.", dark=True)
pts = [("1", "Quality at a discount", "CFHL gives look-through exposure to CIFC's earnings, growing at 23-26% a year, at 41% of the stake's value."),
       ("2", "Skewed outcomes", f"Base Rs {fmt(fv_b)} (+{(fv_b/cmp_-1)*100:.0f}%), bull Rs {fmt(fv_bull)}, bear Rs {fmt(fv_bear)} ({(fv_bear/cmp_-1)*100:.0f}%)."),
       ("3", "Patience required", "Returns come from SOTP value growth and discount narrowing, not dividends. Suited to a 12-24 month horizon.")]
for i, (n, h, b) in enumerate(pts):
    y = 1.6 + i * 1.5
    box(sl, 0.8, y, 0.8, 0.8, AMBER, MSO_SHAPE.OVAL)
    text(sl, 0.8, y, 0.8, 0.8, n, size=26, bold=True, font=HEAD, color=NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    text(sl, 1.9, y - 0.02, 10.5, 0.45, h, size=22, bold=True, font=HEAD, color=WHITE)
    text(sl, 1.9, y + 0.48, 10.5, 0.7, b, size=16, color="CADCE3")
text(sl, 0.8, 6.0, 11.6, 0.8, "Next steps: refresh prices to a single date, recompute peer discounts from filings, and track Chola MS Q3FY27 combined ratio against the Rs 60 Cr H2 PBT assumption.", size=14, color=AMBER)

# 14 Disclaimer
sl = slide("Basis of preparation and disclosures", "Closing disclosures slide.")
bullets(sl, 0.6, 1.5, 12.1, 5.2, [
    ("Sources.", "Cholamandalam Financial Holdings annual report FY26, Q1FY27 and Q2FY27 results filed with BSE, and the in-house CFHL holdco model dated 24-Dec-2026."),
    ("Forecasts.", "CIFC FY27E-FY30E come from the in-house CIFC model re-based on 25-Nov-2026. Chola MS forecasts, the target multiples (3.8x CIFC P/ABV, 1.8x Chola MS P/B) and the 50% holding discount are judgement inputs."),
    ("Prices.", "CFHL Rs 1,400.70 (17-Dec-2026) and CIFC Rs 1,729.40 (22-Dec-2026) are public quotes from different days and have not been refreshed to one date."),
    ("Peers.", "Bajaj Holdings discounts are drawn from public commentary and are indicative only."),
    ("Status.", "Unrated. This material is for institutional discussion, is not a recommendation to buy or sell, and should be read with the accompanying holdco model and report."),
], size=15, gap=14)

import sys; sys.path.insert(0, D)
import deck_notes
_n = deck_notes.notes(wb)
assert len(_n) == len(prs.slides), (len(_n), len(prs.slides))
for _sl, _t in zip(prs.slides, _n): _sl.notes_slide.notes_text_frame.text = _t
out = D + r"\Cholamandalam Financial Holdings - Institutional Deck.pptx"
prs.save(out); print("saved", out)
