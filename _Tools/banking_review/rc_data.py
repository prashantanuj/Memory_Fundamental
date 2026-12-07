import openpyxl
wb = openpyxl.load_workbook(r"D:\AI Work\Result Review\Review sheet - All Banks.xlsx", data_only=True)
QS = [wb["NII growth"].cell(3, c).value for c in range(2, 28)]
QC = {q: i + 2 for i, q in enumerate(QS)}
PUB = list(range(5, 14)); PVT = list(range(17, 32))
assert wb["NII growth"].cell(31, 1).value.startswith("Tamilnad") and wb["NII growth"].cell(13, 1).value; ALL = PUB + PVT
SEG = {"Public": PUB, "Private": PVT, "All banks": ALL}
def qrange(a, b): return QS[QS.index(a):QS.index(b) + 1]
def name(row): return wb["NII growth"].cell(row, 1).value
def v(tab, row, q):
    x = wb[tab].cell(row, QC[q]).value
    return x if isinstance(x, (int, float)) else None
def core(tabs, rows, qs):
    """rows with numeric (and nonzero) values on every tab for every quarter in qs"""
    out = []
    for r in rows:
        ok = True
        for t in tabs:
            for q in qs:
                x = v(t, r, q)
                if x is None or x == 0: ok = False; break
            if not ok: break
        if ok: out.append(r)
    return out
def S(tab, rows, q): return sum(v(tab, r, q) or 0 for r in rows)
def prev(q, n=1): return QS[QS.index(q) - n]
