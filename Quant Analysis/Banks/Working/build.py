"""Build the bank quant scorecard from the Banks tab of the valuation file.
Rerun to refresh the Data tab (overwrites the output, including edited weights)."""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as gl, column_index_from_string as ci
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.chart.label import DataLabelList

ROOT = r"D:\AI Work"
SRC = ROOT + r"\Valuation Update\Banks and NBFC Valuation Estimates.xlsx"
OUT = ROOT + r"\Quant Analysis\Banks\Bank Quant Model.xlsx"

# ---------- source ----------
src = openpyxl.load_workbook(SRC, data_only=True)["Banks"]
blocks = {src.cell(3, c).value: c for c in range(13, src.max_column + 1) if src.cell(3, c).value}
YR = {"24": 0, "25": 1, "26": 2, "27": 3, "28": 4}
banks, group = [], None
HEADINGS = {"PRIVATE BANKS": "Private", "PUBLIC SECTOR BANKS": "PSU", "SMALL FINANCE BANKS": "SFB"}
for r in range(5, src.max_row + 1):
    a, name = src.cell(r, 1).value, src.cell(r, 2).value
    if a in HEADINGS:
        group = HEADINGS[a]
    elif name and isinstance(a, int):
        banks.append((name, group, r))
assert len(banks) == 30 and all(g for _, g, _ in banks), banks

def val(r, block, y):
    v = src.cell(r, blocks[block] + YR[y]).value
    return v if isinstance(v, (int, float)) else None

# (header, source block, year, number format)
PCT, X, N = "0.00%", '0.00"x"', "#,##0.0"
RAW = [("RoA FY27E", "ROA(%)", "27", PCT), ("RoE FY27E", "ROE (%)", "27", PCT),
       ("NIM FY27E", "NIM(%)", "27", PCT), ("Cost/Income FY27E", "Cost to Income Ratio(%)", "27", PCT),
       ("GNPA FY26A", "Gross NPA(%)", "26", PCT), ("NNPA FY26A", "Net NPA(%)", "26", PCT),
       ("Credit cost FY27E", "Credit Cost(%)", "27", PCT), ("GNPA FY24A", "Gross NPA(%)", "24", PCT),
       ("Advances FY26A", "Net Advances", "26", "#,##0"), ("Advances FY28E", "Net Advances", "28", "#,##0"),
       ("Deposits FY26A", "Deposits", "26", "#,##0"), ("Deposits FY28E", "Deposits", "28", "#,##0"),
       ("PAT FY26A", "Adj Profit After Tax", "26", "#,##0"), ("PAT FY28E", "Adj Profit After Tax", "28", "#,##0"),
       ("CASA FY26A", "CASA Ratio(%)", "26", PCT), ("CD ratio FY26A", "Credit-Deposit Ratio(%)", "26", PCT),
       ("Tier 1 FY26A", "Tier 1 Ratio", "26", PCT), ("CRAR FY26A", "Capital Adequacy Ratio", "26", PCT),
       ("EPS FY27E (Rs)", "EPS", "27", N), ("Adj BVPS FY27E (Rs)", "Adj BVPS", "27", N)]

# ---------- styles ----------
NAVY = "1F3864"
HF = Font(name="Arial", bold=True, color="FFFFFF", size=9)
HFILL = PatternFill("solid", fgColor=NAVY)
BF = Font(name="Arial", size=9)
BB = Font(name="Arial", size=9, bold=True)
INP = Font(name="Arial", size=9, color="0000FF")
TF = Font(name="Arial", size=13, bold=True, color=NAVY)
NF = Font(name="Arial", size=8, italic=True, color="595959")
YEL = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="D9D9D9")
BOX = Border(bottom=thin)
HEAT = ColorScaleRule(start_type="min", start_color="F8CBAD", mid_type="percentile",
                      mid_value=50, mid_color="FFFFFF", end_type="max", end_color="A9D08E")

def title(ws, text, sub):
    ws["A1"], ws["A2"] = text, sub
    ws["A1"].font, ws["A2"].font = TF, NF
    ws.sheet_view.showGridLines = False

def head(ws, row, col, labels, height=30):
    for i, t in enumerate(labels):
        c = ws.cell(row, col + i, t)
        c.font, c.fill = HF, HFILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height

def put(ws, ref, v, fmt=None, font=BF):
    c = ws[ref]
    c.value, c.font, c.border = v, font, BOX
    if fmt:
        c.number_format = fmt
    return c

wb = openpyxl.Workbook()
dash = wb.active
dash.title = "Dashboard"
wts = wb.create_sheet("Weights")
data = wb.create_sheet("Data")
met = wb.create_sheet("Metrics")
sc = wb.create_sheet("Scores")
reg = wb.create_sheet("Valuation Fit")
meth = wb.create_sheet("Method")

n = len(banks)
FIRST, LAST = 5, 4 + n
rows = range(FIRST, LAST + 1)
span = lambda col, sh: f"{sh}!${col}${FIRST}:${col}${LAST}"

# ---------- Data ----------
title(data, "Input data", "Snapshot of the valuation file (our estimates). Blue = input; overwrite CMP to reprice.")
head(data, 4, 1, ["Bank", "Group", "CMP (Rs)"] + [h for h, *_ in RAW])
D = {}
for i, (h, *_) in enumerate(RAW):
    D[h] = gl(4 + i)
for r, (name, grp, sr) in zip(rows, banks):
    put(data, f"A{r}", name)
    put(data, f"B{r}", grp)
    put(data, f"C{r}", src.cell(sr, 3).value, "#,##0.00", INP)
    for i, (h, block, y, fmt) in enumerate(RAW):
        put(data, f"{gl(4+i)}{r}", val(sr, block, y), fmt, INP)

# ---------- Metrics ----------
# (key, label, pillar, direction, formula, format)
d = lambda h: f"Data!{D[h]}{{r}}"
def cagr(a, b):
    return f'=IF(AND(N({d(a)})>0,N({d(b)})>0),({d(b)}/{d(a)})^0.5-1,"")'
def lvl(h):
    return f'=IF(ISNUMBER({d(h)}),{d(h)},"")'
METRICS = [
    ("RoA FY27E", "Profitability", 1, lvl("RoA FY27E"), PCT),
    ("RoE FY27E", "Profitability", 1, lvl("RoE FY27E"), PCT),
    ("NIM FY27E", "Profitability", 1, lvl("NIM FY27E"), PCT),
    ("Cost/Income FY27E", "Profitability", -1, lvl("Cost/Income FY27E"), PCT),
    ("GNPA FY26A", "Asset quality", -1, lvl("GNPA FY26A"), PCT),
    ("NNPA FY26A", "Asset quality", -1, lvl("NNPA FY26A"), PCT),
    ("Credit cost FY27E", "Asset quality", -1, lvl("Credit cost FY27E"), PCT),
    ("GNPA fall FY24-26", "Asset quality", 1,
     f'=IF(AND(ISNUMBER({d("GNPA FY24A")}),ISNUMBER({d("GNPA FY26A")})),{d("GNPA FY24A")}-{d("GNPA FY26A")},"")', PCT),
    ("Advances CAGR FY26-28E", "Growth", 1, cagr("Advances FY26A", "Advances FY28E"), PCT),
    ("Deposits CAGR FY26-28E", "Growth", 1, cagr("Deposits FY26A", "Deposits FY28E"), PCT),
    ("PAT CAGR FY26-28E", "Growth", 1, cagr("PAT FY26A", "PAT FY28E"), PCT),
    ("CASA FY26A", "Balance sheet", 1, lvl("CASA FY26A"), PCT),
    ("CD ratio FY26A", "Balance sheet", -1, lvl("CD ratio FY26A"), PCT),
    ("Tier 1 FY26A", "Balance sheet", 1, lvl("Tier 1 FY26A"), PCT),
    ("P/ABV FY27E", "Valuation", -1,
     f'=IF(N({d("Adj BVPS FY27E (Rs)")})>0,Data!C{{r}}/{d("Adj BVPS FY27E (Rs)")},"")', X),
    ("P/E FY27E", "Valuation", -1,
     f'=IF(N({d("EPS FY27E (Rs)")})>0,Data!C{{r}}/{d("EPS FY27E (Rs)")},"")', X),
    ("P/ABV gap to RoE fit", "Valuation", -1, "='Valuation Fit'!G{r}", "0%"),
]
PILLARS = ["Profitability", "Asset quality", "Growth", "Balance sheet", "Valuation"]
nm = len(METRICS)

title(met, "Factor metrics", "All formulas on the Data tab. Blank = not meaningful (e.g. loss-making base).")
head(met, 4, 1, ["Bank", "Group"] + [m[0] for m in METRICS])
for r in rows:
    put(met, f"A{r}", f"=Data!A{r}")
    put(met, f"B{r}", f"=Data!B{r}")
    for j, (lab, pil, dr, f, fmt) in enumerate(METRICS):
        put(met, f"{gl(3+j)}{r}", f.format(r=r), fmt)

# ---------- Weights ----------
title(wts, "Weights and settings", "Yellow cells are yours to change. Weights are rescaled, so they need not add to 100.")
head(wts, 4, 1, ["Pillar", "Your weight", "Balanced", "Quality", "Value", "Growth"])
presets = {"Profitability": (25, 20, 30, 15, 20), "Asset quality": (25, 20, 35, 15, 15),
           "Growth": (15, 20, 10, 10, 40), "Balance sheet": (15, 20, 20, 10, 10),
           "Valuation": (20, 20, 5, 50, 15)}
for i, p in enumerate(PILLARS):
    r = 5 + i
    put(wts, f"A{r}", p, font=BB)
    for k, v in enumerate(presets[p]):
        c = put(wts, f"{gl(2+k)}{r}", v, "0", INP)
        if k == 0:
            c.fill = YEL
put(wts, "A10", "Total", font=BB)
for k in range(5):
    L = gl(2 + k)
    put(wts, f"{L}10", f"=SUM({L}5:{L}9)", "0", BB)
put(wts, "A12", "Compare each bank with", font=BB)
put(wts, "B12", "All banks", font=INP).fill = YEL
dv = DataValidation(type="list", formula1='"All banks,Own group"', allow_blank=False)
wts.add_data_validation(dv)
dv.add("B12")
put(wts, "A13", "Cap on z-score (+/-)", font=BB)
put(wts, "B13", 2.5, "0.0", INP).fill = YEL

# ---------- Scores ----------
title(sc, "Z-scores and pillar scores", "z = (value - peer mean) / peer st. dev., sign flipped where lower is better, then capped.")
# stats block under the table
STAT = LAST + 3
GROUPS = ["All banks", "Private", "PSU", "SFB"]
put(sc, f"A{STAT}", "Peer statistics", font=BB)
r0 = STAT + 1
for g, gname in enumerate(GROUPS):
    put(sc, f"A{r0+2*g}", f"Mean - {gname}")
    put(sc, f"A{r0+2*g+1}", f"St dev - {gname}")
    for j, m in enumerate(METRICS):
        col = gl(3 + j)
        rng, grng = span(col, "Metrics"), span("B", "Metrics")
        if gname == "All banks":
            sc[f"{col}{r0+2*g}"] = f"=AVERAGE({rng})"
            sc[f"{col}{r0+2*g+1}"] = f"=STDEV({rng})"
        else:
            sc[f"{col}{r0+2*g}"] = f'=AVERAGEIF({grng},"{gname}",{rng})'
            ref = f"{col}{r0+2*g+1}"
            sc[ref] = ArrayFormula(ref, f'=STDEV(IF(({grng}="{gname}")*ISNUMBER({rng}),{rng}))')
        for k in (0, 1):
            c = sc[f"{col}{r0+2*g+k}"]
            c.font, c.number_format = BF, "0.0000"

pill_col = {p: gl(3 + nm + i) for i, p in enumerate(PILLARS)}
head(sc, 4, 1, ["Bank", "Group"] + [m[0] + " (z)" for m in METRICS] + [p + " score" for p in PILLARS], 42)
SA = f"$A${r0}:$A${r0+7}"
for r in rows:
    put(sc, f"A{r}", f"=Data!A{r}")
    put(sc, f"B{r}", f"=Data!B{r}")
    peer = f'IF(Weights!$B$12="All banks","All banks",$B{r})'
    for j, (lab, pil, dr, f, fmt) in enumerate(METRICS):
        col = gl(3 + j)
        st = f"{col}${r0}:{col}${r0+7}"
        mean = f'INDEX({st},MATCH("Mean - "&{peer},{SA},0))'
        sd = f'INDEX({st},MATCH("St dev - "&{peer},{SA},0))'
        put(sc, f"{col}{r}",
            f'=IF(ISNUMBER(Metrics!{col}{r}),MAX(-Weights!$B$13,MIN(Weights!$B$13,{dr}*(Metrics!{col}{r}-{mean})/{sd})),"")',
            "0.00")
    for p in PILLARS:
        cols = [gl(3 + j) for j, m in enumerate(METRICS) if m[1] == p]
        put(sc, f"{pill_col[p]}{r}", f"=IFERROR(AVERAGE({cols[0]}{r}:{cols[-1]}{r}),0)", "0.00", BB)
sc.conditional_formatting.add(f"C{FIRST}:{gl(2+nm+5)}{LAST}", HEAT)

# ---------- Valuation fit ----------
title(reg, "P/ABV against RoE (cross-section regression, FY27E)",
      "Fitted P/ABV = intercept + slope x RoE. Negative gap = cheaper than its RoE would suggest.")
head(reg, 4, 1, ["Bank", "Group", "RoE FY27E", "P/ABV FY27E", "Fitted P/ABV", "Residual (x)", "Gap to fit"])
pcol = gl(3 + [m[0] for m in METRICS].index("P/ABV FY27E"))
rcol = gl(3 + [m[0] for m in METRICS].index("RoE FY27E"))
for r in rows:
    put(reg, f"A{r}", f"=Data!A{r}")
    put(reg, f"B{r}", f"=Data!B{r}")
    put(reg, f"C{r}", f"=Metrics!{rcol}{r}", PCT)
    put(reg, f"D{r}", f"=Metrics!{pcol}{r}", X)
    put(reg, f"E{r}", f"=$J$5+$J$4*C{r}", X)
    put(reg, f"F{r}", f"=IFERROR(D{r}-E{r},\"\")", X)
    put(reg, f"G{r}", f"=IFERROR(D{r}/MAX(E{r},0.25)-1,\"\")", "0%")
for i, (lab, f, fmt) in enumerate([
        ("Slope", f"=SLOPE(D{FIRST}:D{LAST},C{FIRST}:C{LAST})", "0.00"),
        ("Intercept", f"=INTERCEPT(D{FIRST}:D{LAST},C{FIRST}:C{LAST})", "0.00"),
        ("R-squared", f"=RSQ(D{FIRST}:D{LAST},C{FIRST}:C{LAST})", "0.00"),
        ("Banks in fit", f"=COUNT(D{FIRST}:D{LAST})", "0")]):
    put(reg, f"I{4+i}", lab, font=BB)
    put(reg, f"J{4+i}", f, fmt)
ch = ScatterChart()
ch.title, ch.style = "P/ABV vs RoE, FY27E", 13
ch.x_axis.title, ch.y_axis.title = "RoE FY27E", "P/ABV (x)"
ch.x_axis.number_format = "0%"
ch.x_axis.delete = ch.y_axis.delete = False
xs = Reference(reg, min_col=3, min_row=FIRST, max_row=LAST)
for col, nm_, line in ((4, "Banks", False), (5, "Fitted line", True)):
    s = Series(Reference(reg, min_col=col, min_row=FIRST, max_row=LAST), xs, title=nm_)
    if line:
        s.marker.symbol = "none"
        s.graphicalProperties.line.solidFill = "C00000"
    else:
        s.marker.symbol, s.marker.size = "circle", 7
        s.graphicalProperties.line.noFill = True
    ch.series.append(s)
ch.width, ch.height = 20, 11
reg.add_chart(ch, "I10")

# ---------- Dashboard ----------
title(dash, "Bank Quant Scorecard",
      "Relative ranking on our estimates. A screening tool, not a rating or recommendation. Change weights on the Weights tab.")
# helper columns live on Scores, to the right of pillar scores
base = 3 + nm + len(PILLARS)
names = ["Composite", "Rank key", "Balanced", "Quality", "Value", "Growth", "Quality (ex-valuation)"]
H = {k: gl(base + i) for i, k in enumerate(names)}
head(sc, 4, base, names, 42)
pr = f"{pill_col[PILLARS[0]]}{{r}}:{pill_col[PILLARS[-1]]}{{r}}"
def comp(wc, r):
    return "=(" + "+".join(f"{pill_col[p]}{r}*Weights!${wc}${5+i}" for i, p in enumerate(PILLARS)) + f")/Weights!${wc}$10"
for r in rows:
    put(sc, f"{H['Composite']}{r}", comp("B", r), "0.00", BB)
    put(sc, f"{H['Rank key']}{r}", f"={H['Composite']}{r}-ROW()/10^9", "0.000000")
    for k, wc in zip(("Balanced", "Quality", "Value", "Growth"), "CDEF"):
        put(sc, f"{H[k]}{r}", comp(wc, r), "0.00")
    put(sc, f"{H['Quality (ex-valuation)']}{r}",
        "=(" + "+".join(f"{pill_col[p]}{r}*Weights!$B${5+i}" for i, p in enumerate(PILLARS[:4])) + ")/SUM(Weights!$B$5:$B$8)", "0.00")

hdr = ["Rank", "Bank", "Group", "Composite"] + PILLARS + ["Quintile", "Profile", "P/ABV FY27E", "RoE FY27E",
       "Balanced rank", "Quality rank", "Value rank", "Growth rank", "Flags"]
head(dash, 4, 1, hdr)
S = lambda c: span(c, "Scores")
for r in rows:
    k = r - FIRST + 1
    m = f"$T{r}"
    pick = lambda rng: f"=INDEX({rng},{m})"
    put(dash, f"T{r}", f"=MATCH(LARGE({S(H['Rank key'])},{k}),{S(H['Rank key'])},0)", "0")
    put(dash, f"A{r}", k, "0", BB)
    put(dash, f"B{r}", pick(span("A", "Data")), font=BB)
    put(dash, f"C{r}", pick(span("B", "Data")))
    put(dash, f"D{r}", pick(S(H["Composite"])), "0.00", BB)
    for i, p in enumerate(PILLARS):
        put(dash, f"{gl(5+i)}{r}", pick(S(pill_col[p])), "0.00")
    put(dash, f"J{r}", f'="Q"&MIN(5,INT((A{r}-1)*5/{n})+1)')
    put(dash, f"K{r}",
        f'=IF(INDEX({S(H["Quality (ex-valuation)"])},{m})>=0,IF(I{r}>=0,"Strong and cheap","Strong but priced in"),IF(I{r}>=0,"Weak but cheap","Weak and expensive"))')
    put(dash, f"L{r}", pick(span(pcol, "Metrics")), X)
    put(dash, f"M{r}", pick(span(rcol, "Metrics")), PCT)
    for col, key in zip("NOPQ", ("Balanced", "Quality", "Value", "Growth")):
        put(dash, f"{col}{r}", f"=RANK(INDEX({S(H[key])},{m}),{S(H[key])})", "0")
    cr, pat = f"INDEX({span(D['CRAR FY26A'],'Data')},{m})", f"INDEX({span(D['PAT FY26A'],'Data')},{m})"
    cn = gl(3 + [x[0] for x in METRICS].index("PAT CAGR FY26-28E"))
    put(dash, f"R{r}",
        f'=TRIM(IF({cr}<0.15,"CRAR<15% ","")&IF({pat}<=0,"FY26 loss ","")&IF(INDEX({span(cn,"Metrics")},{m})="","PAT CAGR n.m.",""))')
dash.column_dimensions["T"].hidden = True
dash.conditional_formatting.add(f"D{FIRST}:I{LAST}", HEAT)
dash.cell(LAST + 2, 1, "Scores are standard deviations from the peer average (0 = average, positive = better). "
          "Rank columns N-Q show how the order moves under the preset weights.").font = NF
dash.cell(LAST + 3, 1, "Not back-tested: there is no price history in this model, so it does not show that high scores earn higher returns.").font = NF

# ---------- Method ----------
title(meth, "Method", "How the score is built")
head(meth, 4, 1, ["Pillar", "Metric", "Better when"])
for i, (lab, pil, dr, *_ ) in enumerate(METRICS):
    put(meth, f"A{5+i}", pil, font=BB)
    put(meth, f"B{5+i}", lab)
    put(meth, f"C{5+i}", "Higher" if dr == 1 else "Lower")
notes = ["Each metric is turned into a z-score against all banks or the bank's own group, capped to limit outliers.",
         "Pillar score = simple average of its available z-scores. Composite = weighted average of the five pillars.",
         "Missing metrics are left out of the pillar average, not treated as zero.",
         "SFB group has only five names, so own-group scores there are noisy.",
         "CMP is a snapshot taken when the model was built; edit Data column C to reprice.",
         "To refresh estimates, rerun Quant Analysis\\Banks\\Working\\build.py (this resets edited weights and CMPs)."]
for i, t in enumerate(notes):
    meth.cell(7 + nm + i, 1, t).font = BF

# ---------- layout ----------
def widths(ws, first, rest):
    for i, w in enumerate(first, 1):
        ws.column_dimensions[gl(i)].width = w
    for i in range(len(first) + 1, rest[1] + 1):
        ws.column_dimensions[gl(i)].width = rest[0]
widths(dash, [6, 30, 8, 11, 13, 11, 9, 10, 10, 8, 20, 10, 10, 9, 9, 8, 8, 24], (10, 18))
widths(data, [30, 8, 10], (13, 3 + len(RAW)))
widths(met, [30, 8], (12, 2 + nm))
widths(sc, [30, 8], (11, base + len(names) - 1))
widths(reg, [30, 8, 11, 11, 11, 11, 10, 3, 13, 9], (9, 10))
widths(wts, [24, 13, 11, 11, 11, 11], (11, 6))
widths(meth, [16, 28, 12], (12, 3))
for ws, pane in ((dash, "C5"), (data, "C5"), (met, "C5"), (sc, "C5"), (reg, "B5")):
    ws.freeze_panes = pane
for ws in wb:
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
import os
os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print("saved", n, "banks", nm, "metrics")

# keep CMP linked to live stock cells
import subprocess, sys
subprocess.run([sys.executable, r"D:\AI Work\Quant Analysis\live_prices.py", OUT], check=True)
