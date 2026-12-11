"""Point-in-time back-test of the bank scorecard.
At each 30 June (2024, 2025, 2026) banks are scored on that year's actuals (FY24A/25A/26A) and
that day's price, held 12 months. Inputs: valuation file Banks tab + prices.csv (prices.py)."""
import csv, datetime as dt, statistics as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as gl
from openpyxl.chart import LineChart, Reference

ROOT = r"D:\AI Work"
FOLDER = ROOT + r"\Quant Analysis\NBFC"
OUT = FOLDER + r"\NBFC Quant Backtest.xlsx"

ws = openpyxl.load_workbook(ROOT + r"\Valuation Update\Banks and NBFC Valuation Estimates.xlsx",
                            data_only=True)["NBFCs"]
blocks = {ws.cell(3, c).value: c for c in range(13, ws.max_column + 1) if ws.cell(3, c).value}
GROUP_OF = {"DIVERSIFIED NBFCS": "Diversified", "HOUSING FINANCE": "Housing"}
banks, group = [], None
for r in range(5, ws.max_row + 1):
    a, name = ws.cell(r, 1).value, ws.cell(r, 2).value
    if isinstance(a, str) and a.isupper():
        group = GROUP_OF.get(a, "Specialised")
    elif name and isinstance(a, int) and name != "Jio Financial Services":
        banks.append((name, group, r))
N = len(banks)
assert N == 31

def val(r, block, i):
    v = ws.cell(r, blocks[block] + i).value
    return v if isinstance(v, (int, float)) else None

px = {}
for row in csv.DictReader(open(FOLDER + r"\prices.csv", encoding="utf-8")):
    px.setdefault(row["bank"], []).append((dt.date.fromisoformat(row["date"]),
                                           float(row["close"]), float(row["adjclose"])))
def listed(bank, d):
    return px[bank][0][0] <= d

def at(bank, d):
    """Last (date, close, adjclose) on or before d, no more than 10 days old."""
    rec = [x for x in px[bank] if x[0] <= d][-1]
    assert (d - rec[0]).days <= 10, (bank, d, rec)
    return rec

# Per-share figures not yet restated for a later split in the source model.
PER_SHARE_FIX = {("Shriram Finance", 0): 5.0}

PILLARS = ["Profitability", "Asset quality", "Growth", "Balance sheet", "Valuation"]
WEIGHTS = {"Default": (25, 25, 15, 15, 20), "Balanced": (20, 20, 20, 20, 20),
           "Quality": (30, 35, 10, 20, 5), "Value": (15, 15, 10, 10, 50), "Growth tilt": (20, 15, 40, 10, 15)}
VARIANTS = ["Default", "Default, all NBFCs", "Balanced", "Quality", "Value", "Growth tilt"] + PILLARS
CAP = 2.5

def metrics(r, bank, i, price):
    g = lambda b: val(r, b, i)
    fix = PER_SHARE_FIX.get((bank, i), 1.0)
    bv, eps = g("Adj BVPS"), g("EPS")
    pabv = price / (bv / fix) if bv and bv > 0 else None
    pe = price / (eps / fix) if eps and eps > 0 else None
    def prior(b):
        return val(r, b, i - 1) if i > 0 else None
    nnpa_fall = None
    if prior("Net NPA(%)") is not None and g("Net NPA(%)") is not None:
        nnpa_fall = prior("Net NPA(%)") - g("Net NPA(%)")
    nii0, nii1 = prior("Net Interest Income"), g("Net Interest Income")
    nii_g = nii1 / nii0 - 1 if nii0 and nii1 and nii0 > 0 else None
    roa, roe = g("ROA(%)"), g("ROE (%)")
    lev = roe / roa if roa and roe is not None and roa > 0 else None
    return [("Profitability", 1, roa), ("Profitability", 1, roe), ("Profitability", 1, g("NIM(%)")),
            ("Profitability", -1, g("Cost to Income Ratio(%)")), ("Profitability", -1, g("Cost to Avg Assets (%)")),
            ("Asset quality", -1, g("Net NPA(%)")), ("Asset quality", -1, g("Credit Cost (%)")),
            ("Asset quality", 1, nnpa_fall),
            ("Growth", 1, g("Net Advances Growth")), ("Growth", 1, nii_g), ("Growth", 1, g("PAT Growth (%)")),
            ("Balance sheet", 1, g("Capital Adequacy Ratio")), ("Balance sheet", -1, lev),
            ("Valuation", -1, pabv), ("Valuation", -1, pe)], pabv, roe

def zs(values, direction, peers):
    n = len(values)
    out = [None] * n
    for grp in set(peers):
        idx = [k for k in range(n) if peers[k] == grp and values[k] is not None]
        if len(idx) < 3:
            continue
        xs = [values[k] for k in idx]
        m, s = st.mean(xs), st.stdev(xs)
        for k in idx:
            if s:
                out[k] = max(-CAP, min(CAP, direction * (values[k] - m) / s))
    return out

def score(date, i):
    members = [b for b in banks if listed(b[0], date)]
    n = len(members)
    raw = [metrics(r, name, i, at(name, date)[1]) for name, _, r in members]
    pabv, roe = [x[1] for x in raw], [x[2] for x in raw]
    pts = [(x, y) for x, y in zip(roe, pabv) if x is not None and y is not None]
    slope, icpt = st.linear_regression(*zip(*pts))
    gap = [None if p is None or e is None else p / max(icpt + slope * e, 0.25) - 1
           for p, e in zip(pabv, roe)]
    cols = [[raw[k][0][j] for k in range(n)] for j in range(len(raw[0][0]))]
    cols.append([("Valuation", -1, v) for v in gap])
    def pillars(peers):
        z = [(c[0][0], zs([v[2] for v in c], c[0][1], peers)) for c in cols]
        res = {}
        for p in PILLARS:
            res[p] = []
            for k in range(n):
                have = [col[k] for pil, col in z if pil == p and col[k] is not None]
                res[p].append(st.mean(have) if have else 0.0)
        return res
    grpp = pillars([g for _, g, _ in members])
    allp = pillars(["All"] * n)
    comp = lambda P, w: [sum(P[p][k] * w[j] for j, p in enumerate(PILLARS)) / sum(w) for k in range(n)]
    sc_ = {"Default": comp(grpp, WEIGHTS["Default"]), "Default, all NBFCs": comp(allp, WEIGHTS["Default"])}
    for key in ("Balanced", "Quality", "Value", "Growth tilt"):
        sc_[key] = comp(grpp, WEIGHTS[key])
    sc_.update(grpp)
    return members, sc_

# ---------- periods ----------
end = max(x[0] for x in px["Bajaj Finance"])
def month_end(y, m):
    return dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)
edges, y, m = [], 2024, 6
while month_end(y, m) < end:
    edges.append(month_end(y, m))
    y, m = (y + (m == 12), m % 12 + 1)
edges.append(end)
formations = [dt.date(2024, 6, 30), dt.date(2025, 6, 30), dt.date(2026, 6, 30)]
scores = [score(d, i) for i, d in enumerate(formations)]
months = []
for a, b in zip(edges, edges[1:]):
    f = max(i for i, d in enumerate(formations) if d <= a)
    rets = [at(n, b)[2] / at(n, a)[2] - 1 for n, _, _ in scores[f][0]]
    months.append((a, b, f, rets))
M = len(months)

# ---------- workbook ----------
NAVY = "1F3864"
HF, HFILL = Font(name="Arial", bold=True, color="FFFFFF", size=9), PatternFill("solid", fgColor=NAVY)
BF, BB = Font(name="Arial", size=9), Font(name="Arial", size=9, bold=True)
TF = Font(name="Arial", size=13, bold=True, color=NAVY)
NF = Font(name="Arial", size=8, italic=True, color="595959")

def head(sh, row, labels, height=40):
    for i, t in enumerate(labels, 1):
        c = sh.cell(row, i, t)
        c.font, c.fill = HF, HFILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sh.row_dimensions[row].height = height

def put(sh, row, col, v, fmt=None, font=BF):
    c = sh.cell(row, col, v)
    c.font = font
    if fmt:
        c.number_format = fmt
    return c

def title(sh, t, sub):
    sh["A1"], sh["A2"] = t, sub
    sh["A1"].font, sh["A2"].font = TF, NF
    sh.sheet_view.showGridLines = False

wb = openpyxl.Workbook()
sm = wb.active
sm.title = "Summary"
mo = wb.create_sheet("Monthly")
pn = wb.create_sheet("Panel")
V = len(VARIANTS)

# Panel: one block of N rows per month; score columns E.., rank columns after them
title(pn, "Panel: score held and return earned, by company and month",
      "Total return from dividend- and split-adjusted prices. Rank 1 = highest.")
head(pn, 4, ["Month end", "Company", "Group", "Return"] + [v + " score" for v in VARIANTS]
     + [v + " rank" for v in VARIANTS] + ["Return rank"])
sc_col = [gl(5 + j) for j in range(V)]
rk_col = [gl(5 + V + j) for j in range(V)]
rr_col = gl(5 + 2 * V)
blocks_, nxt = [], 5
for t, (a, b, f, rets) in enumerate(months):
    members, vals_ = scores[f]
    top, bot = nxt, nxt + len(members) - 1
    nxt = bot + 1
    blocks_.append((top, bot, len(members)))
    for k, (name, grp, _) in enumerate(members):
        r = top + k
        put(pn, r, 1, b, "dd-mmm-yy")
        put(pn, r, 2, name)
        put(pn, r, 3, grp)
        put(pn, r, 4, rets[k], "0.0%")
        for j, v in enumerate(VARIANTS):
            put(pn, r, 5 + j, round(vals_[v][k], 6), "0.00")
            put(pn, r, 5 + V + j, f"=_xlfn.RANK.AVG({sc_col[j]}{r},{sc_col[j]}${top}:{sc_col[j]}${bot})", "0")
        put(pn, r, 5 + 2 * V, f"=_xlfn.RANK.AVG(D{r},D${top}:D${bot})", "0")
pn.freeze_panes = "C5"
pn.column_dimensions["A"].width, pn.column_dimensions["B"].width = 10, 28
for c in range(3, 6 + 2 * V):
    pn.column_dimensions[gl(c)].width = 11

# Monthly: per variant IC, top quintile, bottom quintile, cumulative top and bottom
title(mo, "Monthly results", "IC = rank correlation of score with that month's return. Top/bottom = 6 companies, equal weight.")
labels = ["Month end", "All listed NBFCs", "All cumulative"]
for v in VARIANTS:
    labels += [f"{v}: IC", f"{v}: top 6", f"{v}: bottom 6", f"{v}: top cumulative", f"{v}: bottom cumulative"]
head(mo, 4, labels, 52)
for t, (a, b, f, rets) in enumerate(months):
    r = 5 + t
    top, bot, n_ = blocks_[t]
    rng = lambda c: f"Panel!${c}${top}:${c}${bot}"
    put(mo, r, 1, b, "dd-mmm-yy")
    put(mo, r, 2, f"=AVERAGE({rng('D')})", "0.0%")
    prev = lambda c: f"(1+{c}{r-1})*" if t else ""
    put(mo, r, 3, f"={prev('C')}(1+B{r})-1", "0.0%")
    for j in range(V):
        base = 4 + 5 * j
        ic, tp, bt, ct, cb = (gl(base + x) for x in range(5))
        put(mo, r, base, f"=CORREL({rng(rk_col[j])},{rng(rr_col)})", "0.00")
        put(mo, r, base + 1, f'=AVERAGEIF({rng(rk_col[j])},"<=6.5",{rng("D")})', "0.0%")
        put(mo, r, base + 2, f'=AVERAGEIF({rng(rk_col[j])},">={n_ - 5.5}",{rng("D")})', "0.0%")
        put(mo, r, base + 3, f"={prev(ct)}(1+{tp}{r})-1" if t else f"={tp}{r}", "0.0%")
        put(mo, r, base + 4, f"={prev(cb)}(1+{bt}{r})-1" if t else f"={bt}{r}", "0.0%")
mo.freeze_panes = "B5"
mo.column_dimensions["A"].width = 10
for c in range(2, 4 + 5 * V):
    mo.column_dimensions[gl(c)].width = 11
last = 4 + M

# Summary
title(sm, "NBFC quant scorecard: back-test",
      f"Scores set each 30 June on that year's actuals and price, held 12 months. "
      f"Jul-2024 to {end:%d-%b-%Y} ({M} months, 3 score dates).")
put(sm, 3, 1, "Years in window", font=BB)
put(sm, 3, 2, round((end - edges[0]).days / 365.25, 4), "0.00")
head(sm, 5, ["Score tested", "Mean monthly IC", "IC t-stat", "Months IC > 0", "Top 6 total return",
             "Bottom 6 total return", "Top 6 p.a.", "Bottom 6 p.a.", "Top minus bottom p.a.", "Top 6 minus all p.a."])
for j, v in enumerate(VARIANTS):
    r = 6 + j
    base = 4 + 5 * j
    col = lambda x: f"Monthly!${gl(base + x)}$5:${gl(base + x)}${last}"
    put(sm, r, 1, v, font=BB)
    put(sm, r, 2, f"=AVERAGE({col(0)})", "0.000")
    put(sm, r, 3, f"=B{r}/STDEV({col(0)})*SQRT(COUNT({col(0)}))", "0.00")
    put(sm, r, 4, f'=COUNTIF({col(0)},">0")/COUNT({col(0)})', "0%")
    put(sm, r, 5, f"=Monthly!{gl(base+3)}{last}", "0.0%")
    put(sm, r, 6, f"=Monthly!{gl(base+4)}{last}", "0.0%")
    put(sm, r, 7, f"=(1+E{r})^(1/$B$3)-1", "0.0%")
    put(sm, r, 8, f"=(1+F{r})^(1/$B$3)-1", "0.0%")
    put(sm, r, 9, f"=G{r}-H{r}", "0.0%")
    put(sm, r, 10, f"=G{r}-((1+Monthly!$C${last})^(1/$B$3)-1)", "0.0%")
r = 6 + V
put(sm, r, 1, "All listed NBFCs, equal weight", font=BB)
put(sm, r, 5, f"=Monthly!C{last}", "0.0%")
put(sm, r, 7, f"=(1+E{r})^(1/$B$3)-1", "0.0%")

# by holding year
r += 2
put(sm, r, 1, "Top 6 minus bottom 6, by holding year (not annualised)", font=BB)
head_row = r + 1
spans = []
for i, d in enumerate(formations):
    idx = [t for t, mth in enumerate(months) if mth[2] == i]
    spans.append((5 + idx[0], 5 + idx[-1], len(idx)))
head(sm, head_row, ["Score tested"] + [f"From Jul-{d.year} ({s[2]} months)" for d, s in zip(formations, spans)], 30)
for j, v in enumerate(VARIANTS):
    rr = head_row + 1 + j
    base = 4 + 5 * j
    put(sm, rr, 1, v)
    for i, (a, b, _) in enumerate(spans):
        t_, b_ = (f"Monthly!{gl(base+x)}{a}:{gl(base+x)}{b}" for x in (1, 2))
        put(sm, rr, 2 + i, f"=EXP(SUMPRODUCT(LN(1+{t_})))-EXP(SUMPRODUCT(LN(1+{b_})))", "0.0%")
nr = head_row + V + 2
for k, note in enumerate([
        "How to read: IC above 0 means higher-scored banks did better that month. A t-stat below about 2 is not distinguishable from luck.",
        "The t-stat flatters: each score is held for 12 months, so there are only three independent score dates.",
        "Differs from the live model: uses past actuals (and trailing growth), because estimates as they stood then are not available.",
        "Biases: the companies are today's list, each included only once listed; historical figures are as the models carry them now, including any restatements.",
        "No trading costs, taxes or liquidity limits. Not investment advice."]):
    put(sm, nr + k, 1, note, font=NF)
ch = LineChart()
ch.title = "Default score: cumulative return"
ch.y_axis.number_format = "0%"
ch.x_axis.number_format = "mmm-yy"
ch.x_axis.delete = ch.y_axis.delete = False
for c, name in ((7, "Top 6"), (8, "Bottom 6"), (3, "All listed")):
    ch.add_data(Reference(mo, min_col=c, min_row=4, max_row=last), titles_from_data=True)
    from openpyxl.chart.series import SeriesLabel
    ch.series[-1].tx = SeriesLabel(v=name)
    ch.series[-1].smooth = False
ch.set_categories(Reference(mo, min_col=1, min_row=5, max_row=last))
ch.width, ch.height = 22, 10
sm.add_chart(ch, "L5")
sm.column_dimensions["A"].width = 28
for c in "BCDEFGHIJ":
    sm.column_dimensions[c].width = 13
for sh in wb:
    sh.page_setup.orientation = "landscape"
    sh.page_setup.fitToWidth, sh.page_setup.fitToHeight = 1, 0
    sh.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print("saved", M, "months, to", end)
for i, d in enumerate(formations):
    members, v = scores[i]
    order = sorted(range(len(members)), key=lambda k: -v["Default"][k])
    print(d.year, len(members), "top", [members[k][0] for k in order[:6]], "\n     bottom", [members[k][0] for k in order[-6:]])
