import formulas, warnings
warnings.filterwarnings("ignore")
FN = "Shriram Finance - Financial Model.xlsx"
xl = formulas.ExcelModel().loads(FN).finish()
sol = xl.calculate()

def g(sheet, cell):
    key = f"'[{FN}]{sheet.upper()}'!{cell}"
    try:
        v = sol[key].value
        try:
            return float(v[0,0])
        except Exception:
            try: return float(v)
            except Exception: return v
    except KeyError:
        return "<missing>"

cols = ['B','C','D','E','F','G','H','I']
yrs  = ['FY23A','FY24A','FY25A','FY26A','FY27E','FY28E','FY29E','FY30E']

print("=== BS CHECK (row 28, must be 0) ===")
for c,y in zip(cols,yrs):
    print(f"  {y}: {g('BS', c+'28'):.4f}")

def row(sheet, r, fmt="{:,.1f}"):
    out=[]
    for c in cols:
        v=g(sheet,c+str(r))
        out.append(fmt.format(v) if isinstance(v,float) else str(v))
    return out

print("\n=== PL ===")
for lbl,r in [("Interest Income",5),("Finance Costs",7),("NII",9),("Non-Int Inc",23),
              ("Net Revenue",26),("Total Opex",34),("PPOP",39),("Impairment",42),
              ("PBT",48),("Tax",54),("PAT",57)]:
    print(f"  {lbl:16} " + " ".join(f"{x:>11}" for x in row('PL',r)))

print("\n=== PL ratios ===")
for lbl,r,f in [("Credit Cost %",44,"{:.2%}"),("Cost/Income %",36,"{:.2%}"),("Tax rate impl",55,"{:.2%}")]:
    print(f"  {lbl:16} " + " ".join(f"{x:>9}" for x in row('PL',r,f)))

print("\n=== BS ===")
for lbl,r in [("Net Worth",9),("Total Borrowings",15),("Net Advances",21),("Investments",22),
              ("Cash & Bank",25),("Total Assets",26)]:
    print(f"  {lbl:16} " + " ".join(f"{x:>12}" for x in row('BS',r)))

print("\n=== Segment Profile calibration ===")
print("  II model/actual   " + " ".join(f"{x:>9}" for x in row('Segment Profile',59,"{:.2%}")))
print("  FC model/actual   " + " ".join(f"{x:>9}" for x in row('Segment Profile',81,"{:.2%}")))
print("  Blended yield     " + " ".join(f"{x:>9}" for x in row('Segment Profile',48,"{:.2%}")))
print("  Blended CoF       " + " ".join(f"{x:>9}" for x in row('Segment Profile',74,"{:.2%}")))

print("\n=== Asset Quality ===")
for lbl,r,f in [("GNPA %",29,"{:.2%}"),("NNPA %",30,"{:.2%}"),("PCR %",31,"{:.2%}"),
                ("ECL recon gap",37,"{:,.0f}"),("Credit cost %",41,"{:.2%}")]:
    print(f"  {lbl:14} " + " ".join(f"{x:>9}" for x in row('Asset Quality',r,f)))

print("\n=== Capital Adequacy ===")
for lbl,r,f in [("Tier I",5,"{:,.0f}"),("RWA",15,"{:,.0f}"),("CRAR %",22,"{:.2%}"),("Tier I %",20,"{:.2%}")]:
    print(f"  {lbl:10} " + " ".join(f"{x:>10}" for x in row('Capital Adequacy',r,f)))

print("\n=== Ratios / Exec Summary key ===")
for lbl,sh,r,f in [("ROAE %",'RATIOS',81,"{:.2%}"),("ROAA %",'RATIOS',80,"{:.2%}"),
                   ("NIM % (IEA)",'RATIOS',56,"{:.2%}"),("EPS",'RATIOS',73,"{:.2f}"),
                   ("P/BV",'RATIOS',77,"{}"),("Div/Share",'RATIOS',82,"{:.2f}")]:
    print(f"  {lbl:12} " + " ".join(f"{x:>9}" for x in row(sh,r,f)))
print("  AUM (ExecSumm r26) " + " ".join(f"{x:>10}" for x in row('EXECUTIVE SUMMARY',26,"{:,.0f}")))
