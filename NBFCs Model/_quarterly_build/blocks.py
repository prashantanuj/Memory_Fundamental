import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import addmix
from qbuild import QTRS, COLS


def add_mix(S, key):
    """Interest-rate mix block from the earlier research (addmix.D), re-expressed with formulas."""
    data, note = addmix.D[key]
    S.section("INTEREST-RATE MIX - FLOATING VS FIXED")
    def col(i):
        out = []
        for q in QTRS:
            d = data.get(q)
            out.append(None if d is None else d[i])
        return out
    def mk(fkey, flabel, xkey, xlabel, vals):
        S.inp(fkey, flabel, [v if v is not None else "n.d." for v in vals], fmt="p1", hl=True)
        row = S.keys[fkey]
        vf = []
        for v in vals:
            vf.append("n.d." if v is None else f"=1-[{fkey}]")
        # fixed row as calc, with n.d. text where floating missing
        S.calc(xkey, xlabel, "=1-[%s]" % fkey, fmt="p1")
        r2 = S.keys[xkey]
        r2.vals = [None if v is None else f"=1-[{fkey}]" for v in vals]
        r2.nd = [v is None for v in vals]
    mk("mix_aum_fl", "AUM - floating rate (% of AUM)", "mix_aum_fx", "AUM - fixed rate (% of AUM)", col(0))
    mk("mix_bor_fl", "Borrowings - floating rate (% of borrowings)", "mix_bor_fx", "Borrowings - fixed rate (% of borrowings)", col(1))
    S.note(note)


def growth(S, items, qoq=True, yoy=True):
    S.sub("Growth analytics")
    for k, lab in items:
        if qoq:
            S.qoq(f"{k}_q", f"{lab} - QoQ %", k)
        if yoy:
            S.yoy(f"{k}_y", f"{lab} - YoY % (vs year-ago quarter)", k)


def stage_section(S, s_rows, e_rows, div=None, cc="cc", fmt="n0", s3_label="Stage 3 (GNPA)", extra_note=None):
    """s_rows/e_rows: [(key,label,vals)] for stages (s1,s2,s3 / e1,e2,e3). Builds totals, %, coverage, net NPA, ECL change, implied write-offs."""
    S.sub("Gross loans by stage")
    for k, lab, v in s_rows:
        S.inp(k, lab, v, fmt=fmt, div=div)
    S.calc("s_tot", "Total gross loans (Stage 1+2+3)", "=[s1]+[s2]+[s3]", fmt=fmt, hl=True)
    S.calc("s1p", "Stage 1 - % of gross loans", "=[s1]/[s_tot]", fmt="p1", indent=1)
    S.calc("s2p", "Stage 2 - % of gross loans", "=[s2]/[s_tot]", fmt="p2", indent=1)
    S.calc("s3p", "Stage 3 - % of gross loans (computed GNPA %)", "=[s3]/[s_tot]", fmt="p2", indent=1, bold=True)
    S.qoq("s3_q", "Stage 3 - QoQ %", "s3")
    S.sub("ECL provisions")
    for k, lab, v in e_rows:
        S.inp(k, lab, v, fmt=fmt, div=div)
    S.calc("etot", "Total ECL provision", "=[e1]+[e2]+[e3]", fmt=fmt, hl=True)
    S.calc("c1", "Coverage - Stage 1 (ECL / Stage 1)", "=[e1]/[s1]", fmt="p2", indent=1)
    S.calc("c2", "Coverage - Stage 2", "=[e2]/[s2]", fmt="p1", indent=1)
    S.calc("c3", "Coverage - Stage 3 (PCR)", "=[e3]/[s3]", fmt="p1", indent=1, bold=True)
    S.calc("ctot", "Total ECL / gross loans", "=[etot]/[s_tot]", fmt="p2", indent=1)
    S.calc("nnpa_a", "Net Stage 3 (Rs Cr) = Stage 3 - Stage 3 ECL", "=[s3]-[e3]", fmt="n1")
    S.calc("nnpa_c", "Net Stage 3 % of net loans (computed NNPA %)", "=[nnpa_a]/([s_tot]-[etot])", fmt="p2", bold=True)
    S.calc("ecl_chg", "Change in total ECL during the quarter", "=[etot]-[etot@p]", fmt="n1", cols=COLS[1:])
    if cc:
        S.calc("wo", "Implied write-offs / other adj. (credit cost - change in ECL)", f"=[{cc}]-[ecl_chg]", fmt="n1", cols=COLS[1:])
    if extra_note:
        S.note(extra_note)


def bs_section(S, equity, liabs, assets, div=None, fmt="n0", shares=None, fv=None, borr_key=None, int_assets=None):
    """equity/liabs/assets: [(key,label,vals)]; builds nw, tl, ta, check, BVPS (shares=[..] in Cr or key of existing share capital & fv)."""
    S.sub("Liabilities & equity")
    for k, lab, v in equity:
        S.inp(k, lab, v, fmt=fmt, div=div)
    S.calc("nw", "Net worth", "=" + "+".join(f"[{k}]" for k, _, _ in equity), fmt=fmt, hl=True)
    for k, lab, v in liabs:
        S.inp(k, lab, v, fmt=fmt, div=div)
    S.calc("tl", "Total liabilities & equity", "=[nw]+" + "+".join(f"[{k}]" for k, _, _ in liabs), fmt=fmt, hl=True)
    S.sub("Assets")
    for k, lab, v in assets:
        S.inp(k, lab, v, fmt=fmt, div=div)
    S.calc("ta", "Total assets", "=" + "+".join(f"[{k}]" for k, _, _ in assets), fmt=fmt, hl=True)
    S.calc("bs_chk", "Check: total assets - total liabilities & equity (rounding only)", "=ROUND([ta]-[tl],1)", fmt="n1")
    S.qoq("nw_q", "Net worth - QoQ %", "nw")
    S.qoq("ta_q", "Total assets - QoQ %", "ta")
    S.calc("lev_x", "Total assets / net worth (x)", "=[ta]/[nw]", fmt="x2")
    if shares is not None:
        S.inp("shares", "Shares outstanding (Cr)", shares, fmt="n2")
        S.calc("bvps", "Book value per share (Rs)", "=[nw]/[shares]", fmt="n1", bold=True)
    elif fv:
        S.calc("shares", "Shares outstanding (Cr) = share capital / FV", f"=[{equity[0][0]}]/{fv}", fmt="n2")
        S.calc("bvps", "Book value per share (Rs)", "=[nw]/[shares]", fmt="n1", bold=True)


def car_section(S, t1=None, t2=None, tot=None, rwa=None):
    S.section("CAPITAL ADEQUACY")
    if tot is not None:
        S.inp("crar", "CRAR (total)", tot, fmt="p1", hl=True)
        if t1 is not None:
            S.inp("t1", "Tier I", t1, fmt="p1")
        if t2 is not None:
            S.inp("t2", "Tier II", t2, fmt="p1")
    else:
        S.inp("t1", "Tier I capital ratio", t1, fmt="p1")
        S.inp("t2", "Tier II capital ratio", t2, fmt="p1")
        S.calc("crar", "CRAR (Tier I + Tier II)", "=[t1]+[t2]", fmt="p1", hl=True)
    S.bps("crar_b", "CRAR - QoQ change", "crar")
