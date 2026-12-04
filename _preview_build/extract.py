import win32com.client as w, glob, os, json, re, datetime
S=os.path.dirname(os.path.abspath(__file__))
R='D:/AI Work/'
files=[]
for p in glob.glob(R+'Banks Model/*/*'):
    n=os.path.basename(p)
    if n.lower().endswith(('.xls','.xlsx','.xlsm')) and not n.startswith('~') and 'Comparison' not in n: files.append(('B',p))
for d in glob.glob(R+'NBFCs Model/*'):
    if not os.path.isdir(d): continue
    c=glob.glob(d+'/Financial Model/*.xlsx')
    c=[x for x in c if not os.path.basename(x).startswith('~')]
    name=os.path.basename(d)
    if name=='Canfin Home Finance': c=[R+'NBFCs Model/Canfin Home Finance/CanFin Home Finance- Model.xlsm']
    if name=='LIC HSG': c=[d+'/LIC HSG- 2016 New.xlsx']
    if name=='Repco HFL': c=[d+'/Repco Home Finance- Model.xlsm']
    if name=='Sammaan Capital Ltd': c=[d+'/Sammaan Capital - New Financial Model v2.xlsx']
    if c: files.append(('N',c[0]))
xl=w.DispatchEx('Excel.Application'); xl.Visible=False; xl.DisplayAlerts=False; xl.EnableEvents=False; xl.AutomationSecurity=3
def conv(v):
    if isinstance(v,(int,float,str)) or v is None: return v
    return str(v)
for kind,p in files:
    key=os.path.splitext(os.path.basename(p))[0]
    out=S+'/q/'+kind+'__'+re.sub(r'\W+','_',key)+'.json'
    if os.path.exists(out): continue
    try:
        wb=xl.Workbooks.Open(os.path.abspath(p),UpdateLinks=0,ReadOnly=True)
        d={'path':p,'sheets':[s.Name for s in wb.Worksheets],'data':{}}
        for s in wb.Worksheets:
            if re.search(r'qua|qtr|qtl|quater|quarter|first cut',s.Name,re.I) and 'chart' not in s.Name.lower():
                ur=s.UsedRange
                lr=min(ur.Row+ur.Rows.Count-1,450); lc=min(ur.Column+ur.Columns.Count-1,400)
                v=s.Range(s.Cells(1,1),s.Cells(max(lr,2),max(lc,2))).Value
                d['data'][s.Name]=[[conv(x) for x in row] for row in v]
        wb.Close(False)
        json.dump(d,open(out,'w',encoding='utf-8'))
        print(kind,key,list(d['data']))
    except Exception as e:
        print('ERR',p,e)
xl.Quit()
