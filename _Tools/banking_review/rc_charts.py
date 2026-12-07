import pickle, os, openpyxl
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from rc_data import *
M = pickle.load(open("rc_M.pkl", "rb"))
OUT = "rc_img"
os.makedirs(OUT, exist_ok=True)
COL = {"Public": "#E7746B", "Private": "#CFB19C", "All banks": "#BDB3A6"}
plt.rcParams.update({"font.size": 6.5, "axes.spines.top": False, "axes.spines.right": False, "font.family": "DejaVu Sans"})
LV, YY = M["LV"], M["YY"]
SHORT = {"AU Small Finance Bank": "AU", "Kotak Mahindra Bank": "Kotak", "IDFC First Bank": "IDFC First", "RBL Bank": "RBL", "Bank of Baroda": "BoB", "Canara Bank": "Canara", "Union Bank": "Union", "Bank of India": "BoI", "Indian Bank": "Indian",
         "Central Bank of India": "Central", "Bank of Maharashtra": "BoM", "Axis Bank Ltd.": "Axis", "Bandhan Bank": "Bandhan",
         "City Union Bank": "City Union", "DCB": "DCB", "Federal Bank Ltd.": "Federal", "HDFC Bank Ltd.": "HDFC", "ICICI Bank Ltd.": "ICICI",
         "Karnataka Bank": "Karnataka", "Karur Vysya Bank": "KVB", "South Indian Bank": "SIB", "Tamilnad Merchantile Bank": "TMB", "PNB": "PNB", "SBI": "SBI"}
def sh(n): return SHORT.get(n, n)
def fq(q): return q  # Q2FY27 labels
def save(fig, n): fig.tight_layout(); fig.savefig(os.path.join(OUT, n + ".png"), dpi=220); plt.close(fig)
def grouped(data, qs, n, fmt="{:.1f}", pct=True, ylab=None, mult=100, keys=("Public", "Private", "All banks")):
    fig, ax = plt.subplots(figsize=(3.4, 2.3)); w = 0.8 / len(keys); x = np.arange(len(qs))
    for i, k in enumerate(keys):
        vals = [a * mult for a in data[k]]
        b = ax.bar(x + i * w - 0.4 + w / 2, vals, w, color=COL[k], label=k)
        for xi, vv in zip(x + i * w - 0.4 + w / 2, vals): ax.text(xi, vv, fmt.format(vv), ha="center", va="bottom" if vv >= 0 else "top", fontsize=4.6, rotation=90)
    ax.set_xticks(x); ax.set_xticklabels(qs, rotation=90, fontsize=6); ax.axhline(0, color="#888", lw=.5)
    ax.legend(frameon=False, ncol=3, fontsize=6, loc="upper center", bbox_to_anchor=(.5, 1.12))
    if ylab: ax.set_ylabel(ylab)
    ymax = max(max(a * mult for a in data[k]) for k in keys); ax.set_ylim(top=ymax * 1.25 if ymax > 0 else None)
    save(fig, n)
def lines(data, qs, n, fmt="{:.1f}", keys=("Public", "Private", "All banks"), mult=1, ylab=None):
    fig, ax = plt.subplots(figsize=(3.4, 2.3)); x = np.arange(len(qs))
    allv = []
    for k in keys:
        vals = [a * mult for a in data[k]]; allv += vals
        ax.plot(x, vals, marker="o", ms=2.5, lw=1.2, color=COL[k], label=k)
        for xi, vv in zip(x, vals): ax.text(xi, vv, fmt.format(vv), ha="center", va="bottom", fontsize=4.6, color="#555555")
    ax.set_xticks(x); ax.set_xticklabels(qs, rotation=90, fontsize=6)
    lo, hi = min(allv), max(allv); pad = (hi - lo) * .25 or 1; ax.set_ylim(lo - pad, hi + pad)
    ax.legend(frameon=False, ncol=3, fontsize=6, loc="upper center", bbox_to_anchor=(.5, 1.12))
    if ylab: ax.set_ylabel(ylab)
    save(fig, n)
def bars_bank(pairs, n, fmt="{:.1f}", color=None, hl=None, ylim=None):
    pairs = sorted(pairs, key=lambda p: -p[1])
    fig, ax = plt.subplots(figsize=(3.4, 2.3)); x = np.arange(len(pairs))
    cols = [(color or "#E7746B") if p[2] == "Public" else "#CFB19C" for p in pairs]
    ax.bar(x, [p[1] for p in pairs], color=cols)
    for xi, p in zip(x, pairs): ax.text(xi, p[1], fmt.format(p[1]), ha="center", va="bottom" if p[1] >= 0 else "top", fontsize=4.6, rotation=90)
    ax.set_xticks(x); ax.set_xticklabels([sh(p[0]) for p in pairs], rotation=90, fontsize=5.5); ax.axhline(0, color="#888", lw=.5)
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color="#E7746B", label="Public"), Patch(color="#CFB19C", label="Private")], frameon=False, fontsize=6, ncol=2, loc="upper right")
    vals = [p[1] for p in pairs]; rng = max(vals) - min(min(vals), 0); ax.set_ylim(min(min(vals), 0) - rng * .08 if min(vals) < 0 else 0, max(vals) + rng * .3)
    if ylim: ax.set_ylim(*ylim)
    save(fig, n)
def bank_list(tab_needed, q, qprev=None):
    out = []
    for r in ALL:
        if all(v(t, r, q) for t in tab_needed) and (qprev is None or all(v(t, r, qprev) for t in tab_needed)):
            out.append((name(r), r, "Public" if r in PUB else "Private"))
    return out
Q2, Q1, Q2P = "Q2FY27", "Q1FY27", "Q2FY26"
# 1-10
grouped(M["adv"], YY, "e01_adv_trend");
bars_bank([(n, (v("Advances", r, Q2) / v("Advances", r, Q2P) - 1) * 100, s) for n, r, s in bank_list(["Advances"], Q2, Q2P)], "e02_adv_bank")
grouped(M["dep"], YY, "e03_dep_trend")
bars_bank([(n, (v("Deposits", r, Q2) / v("Deposits", r, Q2P) - 1) * 100, s) for n, r, s in bank_list(["Deposits"], Q2, Q2P)], "e04_dep_bank")
lines(M["casa"], LV, "e05_casa", fmt="{:.1f}")
bars_bank([(n, (v("CASA", r, Q2) / v("Deposits", r, Q2) - v("CASA", r, Q1) / v("Deposits", r, Q1)) * 1e4, s) for n, r, s in bank_list(["CASA", "Deposits"], Q2, Q1)], "e06_casa_chg", fmt="{:.0f}")
lines(M["cd"], LV, "e07_cd", fmt="{:.1f}")
bars_bank([(n, (v("Advances", r, Q2) / v("Deposits", r, Q2) - v("Advances", r, Q1) / v("Deposits", r, Q1)) * 1e4, s) for n, r, s in bank_list(["Advances", "Deposits"], Q2, Q1)], "e08_cd_chg", fmt="{:.0f}")
grouped(M["assets"], YY, "e09_assets")
lines(M["rwa"], LV, "e10_rwa", fmt="{:.1f}")
# NII/NIM/OI/CI
grouped(M["nii"], YY, "e11_nii"); lines(M["nim"], LV, "e12_nim", fmt="{:.2f}")
grouped(M["oi"], YY, "e13_oi"); lines(M["ci"], LV, "e14_ci", fmt="{:.1f}")
lines(M["prov_ppp"], LV, "e15_provppp", fmt="{:.1f}"); grouped(M["ppp_yoy"], YY, "e16_ppp")
for seg, rows, nm in (("Public", PUB, "e17_pcr_pub"), ("Private", PVT, "e18_pcr_pvt")):
    pr = [(name(r), (v("GNPA", r, Q2) - v("NNPA", r, Q2)) / v("GNPA", r, Q2) * 100, seg) for r in rows if v("GNPA", r, Q2) and v("NNPA", r, Q2)]
    bars_bank(pr, nm, fmt="{:.1f}", ylim=(0, 110))
lines(M["slip_ratio"], LV, "e19_slipratio", fmt="{:.2f}")
# absolute slippages stacked pub/pvt
def stack(data_p, data_v, qs, n, ylab="Rs bn"):
    fig, ax = plt.subplots(figsize=(3.4, 2.3)); x = np.arange(len(qs))
    ax.bar(x, data_p, color=COL["Public"], label="Public"); ax.bar(x, data_v, bottom=data_p, color=COL["Private"], label="Private")
    for xi, a, b in zip(x, data_p, data_v): ax.text(xi, a + b, "{:.0f}".format(a + b), ha="center", va="bottom", fontsize=5)
    ax.set_xticks(x); ax.set_xticklabels(qs, rotation=90, fontsize=6); ax.set_ylabel(ylab); ax.legend(frameon=False, ncol=2, fontsize=6, loc="upper center", bbox_to_anchor=(.5, 1.12))
    ax.set_ylim(top=max(np.array(data_p) + np.array(data_v)) * 1.15); save(fig, n)
stack(M["slip_abs"]["Public"], M["slip_abs"]["Private"], LV, "e20_slip_abs")
stack(M["slip_exsbi"]["Public"], M["slip_exsbi"]["Private"], LV, "e21_slip_exsbi")
def single(vals, qs, n, color="#E7746B", ylab="Rs bn"):
    fig, ax = plt.subplots(figsize=(3.4, 2.3)); x = np.arange(len(qs))
    ax.bar(x, vals, color=color)
    for xi, vv in zip(x, vals): ax.text(xi, vv, "{:.0f}".format(vv), ha="center", va="bottom", fontsize=5)
    ax.set_xticks(x); ax.set_xticklabels(qs, rotation=90, fontsize=6); ax.set_ylabel(ylab); ax.set_ylim(top=max(vals) * 1.15); save(fig, n)
single(M["red"], LV, "e22_red"); single(M["red_exsbi"], LV, "e23_red_exsbi")
lines(M["gnpa"], LV, "e24_gnpa", fmt="{:.2f}"); lines(M["nnpa"], LV, "e25_nnpa", fmt="{:.2f}")
stack(M["gnpa_abs"]["Public"], M["gnpa_abs"]["Private"], LV, "e26_gnpa_abs")
lines(M["pcr"], LV, "e27_pcr", fmt="{:.1f}")
grouped(M["pat"], YY, "e28_pat")
# valuation scatter
vb = openpyxl.load_workbook(r"D:\AI Work\Valuation Update\Banks and NBFC Valuation Estimates.xlsx", data_only=True)["Banks"]
VAL = []
for r in range(6, 31):
    nm = vb.cell(r, 2).value
    if not nm or vb.cell(r, 3).value in (None,) or not isinstance(vb.cell(r, 1).value, (int, float, str)) or vb.cell(r, 5).value is None: continue
    sector = vb.cell(r, 5).value
    if "Small" in sector or nm in ("IndusInd Bank", "Yes Bank"): continue
    g = lambda c: vb.cell(r, c).value
    VAL.append(dict(name=nm, seg="Private" if "Private" in sector else "Public", cmp=g(3), tp=g(12), abv27=g(116), abv28=g(117), pabv27=g(131), pabv28=g(132), roa27=g(121), roa28=g(122), roe27=g(126), roe28=g(127)))
def own(nm, cmp, tp, abv27, abv28, roa27, roa28, roe27, roe28):
    return dict(name=nm, seg="Private", cmp=cmp, tp=tp, abv27=abv27, abv28=abv28, pabv27=cmp / abv27, pabv28=cmp / abv28, roa27=roa27, roa28=roa28, roe27=roe27, roe28=roe28)
VAL.insert(4, own("AU Bank", 962.5, 1065.0, 298.649, 354.87, 0.0166, 0.0161, 0.163, 0.165))
VAL.insert(6, own("IDFC First Bank", 87.59, None, 59.93, 67.391, 0.010, 0.011, 0.090, 0.102))
for d in VAL:
    if d["name"] == "RBL Bank": d["tp"] = None
pickle.dump(VAL, open("rc_val.pkl", "wb"))
for seg, nm in (("Private", "e29_val_pvt"), ("Public", "e30_val_pub")):
    pts = [d for d in VAL if d["seg"] == seg and isinstance(d["pabv27"], (int, float)) and isinstance(d["roe27"], (int, float))]
    fig, ax = plt.subplots(figsize=(3.4, 2.5))
    for d in pts:
        ax.scatter(d["roe27"] * 100 if abs(d["roe27"]) < 2 else d["roe27"], d["pabv27"], color=COL[seg], s=10)
        LAB={"State Bank of India":"SBI","Bank of Baroda":"BoB","Bank of India":"BoI","Bank of Maharashtra":"BoM","Canara Bank":"Canara","Central Bank of India":"Central","Indian Bank":"Indian","Punjab National Bank":"PNB","Union Bank of India":"Union","ICICI Bank":"ICICI","HDFC Bank":"HDFC","Axis Bank":"Axis","Kotak Mahindra Bank":"Kotak","Federal Bank":"Federal","Karur Vysya Bank":"KVB","City Union Bank":"City Union","South Indian Bank":"SIB","Tamilnad Mercantile Bank":"TMB","DCB Bank":"DCB","Karnataka Bank":"Karnataka","IndusInd Bank":"IndusInd","RBL Bank":"RBL","Yes Bank":"Yes","Bandhan Bank":"Bandhan","AU Bank":"AU","IDFC First Bank":"IDFC First"}
        ax.annotate(LAB.get(d["name"],d["name"]), (d["roe27"] * 100 if abs(d["roe27"]) < 2 else d["roe27"], d["pabv27"]), fontsize=5, xytext=(2, 2), textcoords="offset points")
    ax.set_xlabel("RoAE FY27E (%)"); ax.set_ylabel("P/ABV FY27E (x)"); save(fig, nm)
print(len(VAL)); [print(d["name"], d["pabv27"], d["roe27"], d["tp"], d["cmp"]) for d in VAL]
print(sorted(os.listdir(OUT)))

from rc_data import wb
RED, TAN, GREY = "#E7746B", "#CFB19C", "#BDB3A6"
ps = wb["P-ABV vs RoAE"]; res = {}; cnt = {"Private": 0, "Public": 0}
for r in range(5, 70):
    a, b = ps.cell(r, 1).value, ps.cell(r, 2).value
    if b == "Simple average": res[a] = ([ps.cell(r, 12 + k).value for k in range(5)], [ps.cell(r, 17 + k).value * 100 for k in range(5)])
    elif a in cnt and b: cnt[a] += 1
pr = wb["Provisions"]; h = [r for r in range(1, pr.max_row + 1) if str(pr.cell(r, 1).value).startswith("Provisions / total assets")][0]
cols = [c for c in range(2, 40) if pr.cell(h, c).value in LV]
P = {n: [pr.cell(h + i, c).value for c in cols] for i, n in enumerate(("Public", "Private", "All banks"), 1)}
assert [pr.cell(h, c).value for c in cols] == LV and pr.cell(h + 1, 1).value == "Public"
pickle.dump((res, P, cnt), open("res3.pkl", "wb"))
YRS = ["FY24A", "FY25A", "FY26A", "FY27E", "FY28E"]; x = np.arange(5)
def dual(seg, n):
    p, ro = res[seg]
    fig, ax = plt.subplots(figsize=(3.4, 2.3)); ax2 = ax.twinx(); ax2.spines["top"].set_visible(False)
    ax.plot(x, p, marker="o", ms=2.5, lw=1.4, color=RED, label="P/ABV (x, LHS)"); ax2.plot(x, ro, marker="o", ms=2.5, lw=1.4, color=GREY, label="RoAE (%, RHS)")
    for xi, vv in zip(x, p): ax.text(xi, vv, f"{vv:.2f}", ha="center", va="bottom", fontsize=5, color="#555555")
    for xi, vv in zip(x, ro): ax2.text(xi, vv, f"{vv:.1f}%", ha="center", va="bottom", fontsize=5, color="#555555")
    ax.set_xticks(x); ax.set_xticklabels(YRS, fontsize=6)
    lo, hi = min(p), max(p); g = max(hi - lo, 0.4); ax.set_ylim(max(0, lo - g * 2.4), hi + g * 0.5)
    lo2, hi2 = min(ro), max(ro); g2 = max(hi2 - lo2, 2.0); ax2.set_ylim(lo2 - g2 * 0.5, hi2 + g2 * 2.4)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, frameon=False, ncol=2, fontsize=6, loc="upper center", bbox_to_anchor=(.5, 1.14)); save(fig, n)
dual("Private", "e31_pabv_roe_pvt"); dual("Public", "e32_pabv_roe_pub")
fig, ax = plt.subplots(figsize=(3.4, 2.3))
for sg, c in (("Public", RED), ("Private", TAN)):
    ro = res[sg][1]; ax.plot(x, ro, marker="o", ms=2.5, lw=1.4, color=c, label=sg)
    for xi, vv in zip(x, ro): ax.text(xi, vv, f"{vv:.1f}", ha="center", va=("bottom" if sg == "Public" else "top"), fontsize=5, color="#555555")
a = [b for sg in res for b in res[sg][1]]; ax.set_xticks(x); ax.set_xticklabels(YRS, fontsize=6); ax.set_ylim(min(a) - 1.5, max(a) + 1.5)
ax.legend(frameon=False, ncol=2, fontsize=6, loc="upper center", bbox_to_anchor=(.5, 1.12)); save(fig, "e33_roe_seg")
xx = np.arange(len(LV)); al = []
fig, ax = plt.subplots(figsize=(3.4, 2.3))
for k, c in (("Public", RED), ("Private", TAN), ("All banks", GREY)):
    ax.plot(xx, P[k], marker="o", ms=2.5, lw=1.2, color=c, label=k); al += P[k]
    if k != "All banks":
        for xi, vv in zip(xx, P[k]): ax.text(xi, vv, f"{vv:.2f}", ha="center", va=("top" if k == "Public" else "bottom"), fontsize=4.6, color="#555555")
ax.set_xticks(xx); ax.set_xticklabels(LV, rotation=90, fontsize=6); ax.set_ylim(0, max(al) * 1.18)
ax.legend(frameon=False, ncol=3, fontsize=6, loc="upper center", bbox_to_anchor=(.5, 1.12)); save(fig, "e34_prov_assets")
print("cnt", cnt, {k: [round(a, 2) for a in v[0]] for k, v in res.items()}, {k: [round(a, 1) for a in v[1]] for k, v in res.items()}); print({k: [round(a, 2) for a in v] for k, v in P.items()})
