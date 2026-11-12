import formulas, warnings
warnings.filterwarnings("ignore")
FN = "Shriram Finance - Financial Model.xlsx"
xl = formulas.ExcelModel().loads(FN).finish()
sol = xl.calculate()
bad = []
for k, v in sol.items():
    try:
        val = v.value
        s = str(val)
        if any(e in s for e in ("#REF","#NAME","#DIV","#VALUE","#N/A","#NUM","#NULL","CIRCULAR")):
            bad.append((k, s[:60]))
    except Exception:
        pass
print(f"cells scanned: {len(sol)}   error cells: {len(bad)}")
for k,s in bad[:60]:
    print("  ", k, "=>", s)
