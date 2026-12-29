import sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
errs = 0
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith('#'):
                errs += 1; print("ERR", ws.title, c.coordinate, c.value)
print("errors:", errs)
def show(sh, keys=None, maxr=200):
    ws = wb[sh]
    for r in range(1, min(ws.max_row, maxr)+1):
        a = ws.cell(r,1).value
        if a is None: continue
        vals = []
        for c in range(2, 12):
            v = ws.cell(r,c).value
            vals.append(f"{v:,.4g}" if isinstance(v,(int,float)) else ("" if v is None else str(v)[:8]))
        print(f"{r:3d} {str(a)[:55]:55s} " + " | ".join(vals))
for s in sys.argv[2:]:
    print("=====", s); show(s)
