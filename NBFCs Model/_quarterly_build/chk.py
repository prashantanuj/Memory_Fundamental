import openpyxl,sys
sys.stdout.reconfigure(encoding='utf-8')
ws=openpyxl.load_workbook(sys.argv[1],data_only=True)['Quarterly']
lo=int(sys.argv[2]) if len(sys.argv)>2 else 1; hi=int(sys.argv[3]) if len(sys.argv)>3 else ws.max_row
for r in range(lo,hi+1):
    a=ws.cell(r,1).value
    if a is None: continue
    vals=[ws.cell(r,c).value for c in range(2,7)]
    f=lambda v: ('%.4g'%v if isinstance(v,float) else str(v)) if v is not None else '.'
    print(r,str(a)[:52].ljust(52),' '.join(f(v).rjust(9) for v in vals))
