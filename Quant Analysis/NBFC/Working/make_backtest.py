"""Derive the NBFC back-test (backtest.py) from the bank one. Differences: NBFC measures and groups,
and only companies already listed at each score date are included, so block sizes vary."""
import os
HERE = os.path.dirname(os.path.abspath(__file__))
s = open(os.path.join(HERE, r"..\..\Banks\Working\backtest.py"), encoding="utf-8").read()

def between(a, b, new):
    global s
    i, j = s.index(a), s.index(b)
    s = s[:i] + new + s[j:]

def sub(old, new, count=1):
    global s
    assert s.count(old) >= 1, old
    s = s.replace(old, new) if count == 0 else s.replace(old, new, count)

sub('FOLDER = ROOT + r"\\Quant Analysis\\Banks"', 'FOLDER = ROOT + r"\\Quant Analysis\\NBFC"')
sub('Bank Quant Backtest.xlsx', 'NBFC Quant Backtest.xlsx')
sub('["Banks"]', '["NBFCs"]')
between('HEADINGS = {', 'def val(r, block, i):', '''GROUP_OF = {"DIVERSIFIED NBFCS": "Diversified", "HOUSING FINANCE": "Housing"}
banks, group = [], None
for r in range(5, ws.max_row + 1):
    a, name = ws.cell(r, 1).value, ws.cell(r, 2).value
    if isinstance(a, str) and a.isupper():
        group = GROUP_OF.get(a, "Specialised")
    elif name and isinstance(a, int) and name != "Jio Financial Services":
        banks.append((name, group, r))
N = len(banks)
assert N == 31

''')
between('def at(bank, d):', 'PILLARS = [', '''def listed(bank, d):
    return px[bank][0][0] <= d

def at(bank, d):
    """Last (date, close, adjclose) on or before d, no more than 10 days old."""
    rec = [x for x in px[bank] if x[0] <= d][-1]
    assert (d - rec[0]).days <= 10, (bank, d, rec)
    return rec

# Per-share figures not yet restated for a later split in the source model.
PER_SHARE_FIX = {("Shriram Finance", 0): 5.0}

''')
sub('"Value": (15, 15, 10, 10, 50), "Growth tilt": (20, 15, 40, 10, 15)}', '"Value": (15, 15, 10, 10, 50), "Growth tilt": (20, 15, 40, 10, 15)}')
sub('VARIANTS = ["Default", "Default, within group",', 'VARIANTS = ["Default", "Default, all NBFCs",')
between('def metrics(r, bank, i, price):', '# ---------- periods ----------', '''def metrics(r, bank, i, price):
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

''')
sub('end = max(x[0] for x in px[banks[0][0]])', 'end = max(x[0] for x in px["Bajaj Finance"])')
sub('''    rets = [at(n, b)[2] / at(n, a)[2] - 1 for n, _, _ in banks]
    months.append((a, b, f, rets))''', '''    rets = [at(n, b)[2] / at(n, a)[2] - 1 for n, _, _ in scores[f][0]]
    months.append((a, b, f, rets))''')
# panel blocks of varying size
sub('''for t, (a, b, f, rets) in enumerate(months):
    top, bot = 5 + t * N, 4 + (t + 1) * N
    for k, (name, grp, _) in enumerate(banks):''', '''blocks_, nxt = [], 5
for t, (a, b, f, rets) in enumerate(months):
    members, vals_ = scores[f]
    top, bot = nxt, nxt + len(members) - 1
    nxt = bot + 1
    blocks_.append((top, bot, len(members)))
    for k, (name, grp, _) in enumerate(members):''')
sub('round(scores[f][v][k], 6)', 'round(vals_[v][k], 6)')
sub('    r, top, bot = 5 + t, 5 + t * N, 4 + (t + 1) * N\n', '    r = 5 + t\n    top, bot, n_ = blocks_[t]\n')
sub('''f'=AVERAGEIF({rng(rk_col[j])},">=24.5",{rng("D")})\'''', '''f'=AVERAGEIF({rng(rk_col[j])},">={n_ - 5.5}",{rng("D")})\'''')
s = s.replace('"All 30 banks"', '"All listed NBFCs"').replace('"All 30 cumulative"', '"All cumulative"')
s = s.replace('"All 30 banks, equal weight"', '"All listed NBFCs, equal weight"').replace('"Top 6 minus all 30 p.a."', '"Top 6 minus all p.a."')
s = s.replace('"Top/bottom = 6 banks', '"Top/bottom = 6 companies').replace('Top/bottom = 6 banks', 'Top/bottom = 6 companies')
s = s.replace('"Bank quant scorecard: back-test"', '"NBFC quant scorecard: back-test"').replace('"Month end", "Bank", "Group"', '"Month end", "Company", "Group"')
s = s.replace('by bank and month', 'by company and month').replace('"All 30"', '"All listed"').replace("'All 30'", "'All listed'")
s = s.replace("Biases: the 30 banks are today's list;", "Biases: the companies are today's list, each included only once listed;")
sub('(8, "Bottom 6"), (3, "All listed"))', '(8, "Bottom 6"), (3, "All listed"))', 0) if '(8, "Bottom 6"), (3, "All listed"))' in s else None
i = s.index('for i, d in enumerate(formations):\n    order')
s = s[:i] + '''for i, d in enumerate(formations):
    members, v = scores[i]
    order = sorted(range(len(members)), key=lambda k: -v["Default"][k])
    print(d.year, len(members), "top", [members[k][0] for k in order[:6]], "\\n     bottom", [members[k][0] for k in order[-6:]])
'''
open(os.path.join(HERE, "backtest.py"), "w", encoding="utf-8").write(s)
