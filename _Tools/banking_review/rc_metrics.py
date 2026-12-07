from rc_data import *
import pickle
LV = qrange("Q1FY25", "Q2FY27")          # 10 quarters, levels
YY = qrange("Q1FY26", "Q2FY27")          # 6 quarters, yoy
SE = {"Public": None, "Private": None}
def sets(tabs):
    return {"Public": core(tabs, PUB, LV), "Private": core(tabs, PVT, LV)}
def seg_rows(tabs):
    s = sets(tabs); s["All banks"] = s["Public"] + s["Private"]; return s
def ser(tab, rows, qs): return [S(tab, rows, q) for q in qs]
def yoy(tab, rows, qs): return [S(tab, rows, q) / S(tab, rows, prev(q, 4)) - 1 for q in qs]
M = {}
# growth series
for key, tab in (("adv", "Advances"), ("dep", "Deposits"), ("nii", "NII growth"), ("oi", "Other Income"), ("pat", "PAT"), ("assets", "Asset growth")):
    s = seg_rows([tab]); M[key] = {k: yoy(tab, r, YY) for k, r in s.items()}
    M[key + "_n"] = {k: len(r) for k, r in s.items()}
# CASA ratio, CD ratio
s = seg_rows(["CASA", "Deposits"]); M["casa"] = {k: [S("CASA", r, q) / S("Deposits", r, q) * 100 for q in LV] for k, r in s.items()}
s = seg_rows(["Advances", "Deposits"]); M["cd"] = {k: [S("Advances", r, q) / S("Deposits", r, q) * 100 for q in LV] for k, r in s.items()}
# RWA % assets
s = seg_rows(["Risk Weight", "Asset growth"]); M["rwa"] = {k: [S("Risk Weight", r, q) / S("Asset growth", r, q) * 100 for q in LV] for k, r in s.items()}; M["rwa_n"] = {k: len(r) for k, r in s.items()}
# weighted NIM
s = seg_rows(["weighted NIM", "NII growth"]); M["nim"] = {k: [S("NII growth", r, q) * 4 / S("weighted NIM", r, q) * 100 for q in LV] for k, r in s.items()}
# PPP, C/I, provisions
def ppp_row(r, q): return (v("NII growth", r, q) + v("Other Income", r, q)) * (1 - v("Cost to Income", r, q) / 100)
s = seg_rows(["NII growth", "Other Income", "Cost to Income", "Provisions"])
def PPP(rows, q): return sum(ppp_row(r, q) for r in rows)
M["ppp"] = {k: [PPP(r, q) for q in LV] for k, r in s.items()}
M["ppp_q"] = LV
M["ci"] = {k: [(1 - PPP(r, q) / (S("NII growth", r, q) + S("Other Income", r, q))) * 100 for q in LV] for k, r in s.items()}
M["prov_ppp"] = {k: [S("Provisions", r, q) / PPP(r, q) * 100 for q in LV] for k, r in s.items()}
M["ppp_yoy"] = {k: [PPP(r, q) / PPP(r, prev(q, 4)) - 1 for q in YY] for k, r in s.items()}
M["ppp_n"] = {k: len(r) for k, r in s.items()}
M["prov"] = {k: [S("Provisions", r, q) for q in LV] for k, r in s.items()}
# slippages
s = seg_rows(["Slippages", "Advances"])
M["slip_abs"] = {k: [S("Slippages", r, q) / 1000 for q in LV] for k, r in s.items()}
M["slip_ratio"] = {k: [S("Slippages", r, q) * 4 / S("Advances", r, prev(q)) * 100 for q in LV] for k, r in s.items()}
sbi = [5]
M["slip_exsbi"] = {k: [S("Slippages", [x for x in r if x != 5], q) / 1000 for q in LV] for k, r in s.items()}
# asset quality
s = seg_rows(["GNPA", "NNPA", "Advances"])
M["gnpa"] = {k: [S("GNPA", r, q) / S("Advances", r, q) * 100 for q in LV] for k, r in s.items()}
M["nnpa"] = {k: [S("NNPA", r, q) / S("Advances", r, q) * 100 for q in LV] for k, r in s.items()}
M["gnpa_abs"] = {k: [S("GNPA", r, q) / 1000 for q in LV] for k, r in s.items()}
M["pcr"] = {k: [(S("GNPA", r, q) - S("NNPA", r, q)) / S("GNPA", r, q) * 100 for q in LV] for k, r in s.items()}
M["LV"] = LV; M["YY"] = YY
# NPA movement reductions
ws = wb["Quarterly NPA movement"]
blocks = {}
for r in range(5, ws.max_row + 1):
    l = ws.cell(r, 1).value
    if l and "Reductions" in str(l) and not str(l).startswith(("Public", "Private", "All")): blocks[str(l).split(" — ")[0]] = r
def red(rr, q):
    x = ws.cell(rr, QC[q]).value; return x if isinstance(x, (int, float)) else None
good = {b: r for b, r in blocks.items() if all(red(r, q) for q in LV)}
M["red_banks"] = list(good)
M["red"] = [sum(red(r, q) for r in good.values()) / 1000 for q in LV]
M["red_exsbi"] = [sum(red(r, q) for b, r in good.items() if b != "SBI") / 1000 for q in LV]
M["slip_mov"] = [sum(ws.cell(r - 1, QC[q]).value for r in good.values()) / 1000 for q in LV]
M["slip_mov_exsbi"] = [sum(ws.cell(r - 1, QC[q]).value for b, r in good.items() if b != "SBI") / 1000 for q in LV]
pickle.dump(M, open("rc_M.pkl", "wb"))
for k in ("adv", "dep", "nii", "oi", "pat", "assets", "casa", "cd", "rwa", "nim", "ci", "prov_ppp", "ppp_yoy", "slip_ratio", "gnpa", "nnpa", "pcr"):
    print(k, {a: [round(x * (100 if k in ("adv", "dep", "nii", "oi", "pat", "assets", "ppp_yoy") else 1), 2) for x in b[-3:]] for a, b in M[k].items()})
print("red banks", M["red_banks"]); print("red", [round(x) for x in M["red"]]); print("slip_abs all", [round(x) for x in M["slip_abs"]["All banks"]], "mov", [round(x) for x in M["slip_mov"]])
