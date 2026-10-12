import openpyxl,sys
sys.stdout.reconfigure(encoding='utf-8')
def last5(f,sh,n=5,hdr_row=None,maxr=200):
    wb=openpyxl.load_workbook(f,data_only=True); ws=wb[sh]
    # find header row containing 'Q1FY27' in the last cols
    out=[]
    for r in range(1,min(ws.max_row,maxr)+1):
        lab=ws.cell(r,1).value
        vals=[ws.cell(r,c).value for c in range(ws.max_column-n+1,ws.max_column+1)]
        if lab is not None or any(v is not None for v in vals):
            out.append((r,str(lab)[:60] if lab is not None else '',vals))
    return out
if __name__=="__main__":
    f,sh=sys.argv[1],sys.argv[2]
    n=int(sys.argv[3]) if len(sys.argv)>3 else 5
    for r,lab,vals in last5(f,sh,n):
        print(r,lab.ljust(60),[('%.5g'%v if isinstance(v,float) else v) for v in vals])


QT=["Q1FY26","Q2FY26","Q3FY26","Q4FY26","Q1FY27"]
def table(f,sh):
    """label -> [values for Q1FY26..Q1FY27] using the header row that contains those quarter labels (trend block)."""
    wb=openpyxl.load_workbook(f,data_only=True); ws=wb[sh]
    cols=None; hr=None
    for r in range(1,15):
        row=[ws.cell(r,c).value for c in range(1,ws.max_column+1)]
        idx=[]
        for q in QT:
            ii=[i+1 for i,v in enumerate(row) if v==q]
            idx.append(ii[-1] if ii else None)  # last occurrence = trend block
        if all(i is not None for i in idx):
            cols=idx; hr=r; break
    if cols is None: raise ValueError("no header in "+sh)
    out={}
    for r in range(hr+1,ws.max_row+1):
        lab=ws.cell(r,1).value
        if lab is None: continue
        key=str(lab).strip()
        vals=[ws.cell(r,c).value for c in cols]
        if any(v is not None for v in vals):
            k=key; n=2
            while k in out: k=f"{key}#{n}"; n+=1
            out[k]=vals
    return out
def show(f,sh):
    for k,v in table(f,sh).items():
        print(k[:58].ljust(58),[('%.5g'%x if isinstance(x,float) else x) for x in v])
