import openpyxl, os
from openpyxl.styles import Font, PatternFill
from data import extract
SRC='D:/AI Work/Result Preview/Q4FY26E/Business Updates Q4FY26/Banks Q4FY26 Business Updates.xlsx'
OUTD='D:/AI Work/Result Preview/Q3FY27E/Banks/Business Updates'; OUT=OUTD+'/Banks Q3FY27 Business Updates.xlsx'
os.makedirs(OUTD,exist_ok=True)
rv=openpyxl.load_workbook('D:/AI Work/Result Review/Review sheet - All Banks.xlsx',data_only=True,read_only=True)
def sheet(s):
    rows=list(rv[s].iter_rows(values_only=True)); h=[str(v) for v in rows[2]]
    return {str(r[0]).strip():(r[h.index('Q3FY26')],r[h.index('Q2FY27')]) for r in rows[3:34] if r[0]}
RV={k:sheet(k) for k in ('Advances','Deposits','CASA')}
X={x['name']:x for x in extract()}
# template name -> review-sheet name / model name
R={'HDFC':'HDFC Bank Ltd.','South Indian':'South Indian Bank','Bandhan':'Bandhan Bank','Karur':'Karur Vysya Bank','Axis':'Axis Bank Ltd.','Tamilnad':'Tamilnad Merchantile Bank',
   'Karnataka':'Karnataka Bank','Bank of Baroda':'Bank of Baroda','Bank of India':'Bank of India','Bank of Maharashtra':'Bank of Maharashtra','Indian Bank':'Indian Bank',
   'Union':'Union Bank','Punjab National':'PNB'}
M={'IndusInd':'IndusInd Bank','RBL':'RBL Bank','Kotak':'Kotak Mahindra Bank','Yes':'Yes Bank','Equitas':'Equitas Small Finance Bank','Ujjivan':'Ujjivan Small Finance Bank','Utkarsh':'Utkarsh Small Finance Bank'}
def find(d,name):
    for k,v in d.items():
        if name.startswith(k): return v
wb=openpyxl.load_workbook(SRC)
ws=wb['Sheet1']; BLUE='0000FF'; Y=PatternFill('solid',fgColor='FFF2CC')
def font(c,color):
    f=c.font; c.font=Font(name=f.name,size=f.size,bold=f.bold,color=color)
blocks=[(2,3,4,5,6,'Advances',0),(7,8,9,10,11,'Deposits',1),(15,16,17,18,19,'CASA',None)]
banks=[(4,19),(24,31),(35,40)]
ratio=[(12,2,7),(20,15,7)]   # CD ratio L-N, CASA ratio T-V
from openpyxl.utils import get_column_letter as L
for r in (2,3,22,23,33,34):
    for first in (2,7,12,15,20):
        if isinstance(ws.cell(r,first).value,str) and ws.cell(r,first).value.startswith('Q'):
            for k,q in enumerate(('Q3FY26','Q2FY27','Q3FY27')): ws.cell(r,first+k).value=q
ws.cell(3,24).value='Source of pre-filled figures'; ws.cell(3,24).font=Font(bold=True)
stats={'review':0,'model':0,'old':0}
for a,b in banks:
    for r in range(a,b+1):
        nm=str(ws.cell(r,1).value or '').strip()
        if not nm: continue
        old={blk[5]:ws.cell(r,blk[1]).value for blk in blocks}   # Q4FY26 file's Q3FY26 column
        rname=find(R,nm); mname=find(M,nm)
        src='review' if rname else ('model' if mname else 'old')
        stats[src]+=1
        for ya,pv,cur,yoy,qoq,key,mi in blocks:
            if src=='review': vals=RV[key].get(rname,(None,None))
            elif src=='model' and mi is not None:
                x=X[mname]; m=('loans','dep')[mi]; vals=(x[(m,'Q3FY26')],x[(m,'Q2FY27')])
            elif src=='model': vals=(None,None)
            else: vals=(old[key],None)
            for col,v in ((ya,vals[0]),(pv,vals[1])):
                c=ws.cell(r,col); c.value=round(v) if isinstance(v,(int,float)) and v else None; font(c,BLUE)
            c=ws.cell(r,cur); c.value=None; c.fill=Y; font(c,BLUE)
        ws.cell(r,24).value={'review':'Review sheet (gross advances, deposits, CASA)',
            'model':'Company model: NET advances and deposits; enter CASA, or replace with gross from the release',
            'old':'Q3FY26 from earlier business update; enter Q2FY27 from the release'}[src]
        ws.cell(r,24).font=Font(size=9,italic=True)
ws.column_dimensions['X'].width=80
# formulas
allrows=[r for a,b in banks for r in range(a,b+1) if ws.cell(r,1).value]+[20,21,32,41]
def g(num,den): return f'=IF(AND(N({num})>0,N({den})>0),{num}/{den}-1,"")'
def q(num,den): return f'=IF(AND(N({num})>0,N({den})>0),{num}/{den},"")'
def total(r,col):
    c=L(col)
    if r==21: expr=f'{c}20-{c}9-{c}17'; rng=(4,19); excl=(9,17)
    else:
        rng={20:(4,19),32:(24,31),41:(35,40)}[r]; expr=f'SUM({c}{rng[0]}:{c}{rng[1]})'
    base=20 if r==21 else r
    # a total shows only when every listed bank has the figure
    lo,hi={20:(4,19),32:(24,31),41:(35,40)}[base]
    return f'=IF(COUNT({c}{lo}:{c}{hi})=COUNTA($A${lo}:$A${hi}),{expr},"")'
for r in (20,21,32,41):
    for col in (2,3,4,7,8,9,15,16,17): ws.cell(r,col).value=total(r,col)
for r in allrows:
    for ya,pv,cur,yoy,qoq,*_ in blocks:
        ws.cell(r,yoy).value=g(f'{L(cur)}{r}',f'{L(ya)}{r}'); ws.cell(r,qoq).value=g(f'{L(cur)}{r}',f'{L(pv)}{r}')
    for k in range(3):
        ws.cell(r,12+k).value=q(f'{L(2+k)}{r}',f'{L(7+k)}{r}')
        ws.cell(r,20+k).value=q(f'{L(15+k)}{r}',f'{L(7+k)}{r}')
# Sheet2 (Rs bn view)
s2=wb['Sheet2']
if s2.max_row>42:
    for mr in [m for m in s2.merged_cells.ranges if m.min_row>42]: s2.unmerge_cells(str(mr))
    s2.delete_rows(43,s2.max_row-42)
for row_ in s2.iter_rows():
    for c in row_:
        v=c.value
        if isinstance(v,str) and v.startswith('Q') and v[1].isdigit():
            for first in (2,7,12,15,20):
                if first<=c.column<first+3: c.value=('Q3FY26','Q2FY27','Q3FY27')[c.column-first]
import re
for row_ in s2.iter_rows(min_row=3):
    for c in row_:
        v=c.value
        if not (isinstance(v,str) and v.startswith('=')): continue
        m=re.fullmatch(r'=\+?Sheet1!([A-Z]+)(\d+)/1000',v)
        col=c.column; r=c.row
        if m: c.value=f'=IF(N(Sheet1!{m[1]}{m[2]})>0,Sheet1!{m[1]}{m[2]}/1000,"")'
        elif col in (5,10,18): c.value=g(f'{L(col-1)}{r}',f'{L(col-3)}{r}')
        elif col in (6,11,19): c.value=g(f'{L(col-2)}{r}',f'{L(col-3)}{r}')
        elif 12<=col<=14: c.value=q(f'{L(col-10)}{r}',f'{L(col-5)}{r}')
        elif 20<=col<=22: c.value=q(f'{L(col-5)}{r}',f'{L(col-13)}{r}')
        elif col in (2,3,4,7,8,9,15,16,17):   # totals: link to Sheet1 so completeness rule applies
            map_={19:20,20:21,32:32,41:41}
            if r in map_: c.value=f'=IF(N(Sheet1!{L(col)}{map_[r]})>0,Sheet1!{L(col)}{map_[r]}/1000,"")'
            elif r==21: c.value=f'=IF(AND(N({L(col)}19)>0,N({L(col)}3)>0),{L(col)}19-{L(col)}3,"")'
# explicit links for every company and total row
pairs=[(r,r+1) for r in range(3,19)]+[(r,r) for r in list(range(24,32))+list(range(35,41))]+[(19,20),(20,21),(32,32),(41,41)]
for r2,r1 in pairs:
    for col in (2,3,4,7,8,9,15,16,17):
        s2.cell(r2,col).value=f'=IF(N(Sheet1!{L(col)}{r1})>0,Sheet1!{L(col)}{r1}/1000,"")'
    for cur,ya,pv,yoy,qoq in ((4,2,3,5,6),(9,7,8,10,11),(17,15,16,18,19)):
        s2.cell(r2,yoy).value=g(f'{L(cur)}{r2}',f'{L(ya)}{r2}'); s2.cell(r2,qoq).value=g(f'{L(cur)}{r2}',f'{L(pv)}{r2}')
    for k in range(3):
        s2.cell(r2,12+k).value=q(f'{L(2+k)}{r2}',f'{L(7+k)}{r2}'); s2.cell(r2,20+k).value=q(f'{L(15+k)}{r2}',f'{L(7+k)}{r2}')
wb.active=0
wb.save(OUT)
import win32com.client
xl=win32com.client.DispatchEx('Excel.Application'); xl.Visible=False; xl.DisplayAlerts=False
try:
    w=xl.Workbooks.Open(os.path.abspath(OUT)); xl.CalculateFull(); w.Save(); w.Close()
finally: xl.Quit()
wv=openpyxl.load_workbook(OUT,data_only=True)
print(stats,'errors',[(s.title,c.coordinate,c.value) for s in wv.worksheets for rw in s.iter_rows() for c in rw if isinstance(c.value,str) and c.value.startswith('#')][:6])
for s in wv.worksheets:
    print('==',s.title,s.max_row)
    for r in range(1,s.max_row+1):
        v=[s.cell(r,c).value for c in (1,2,3,4,7,8,12,13,15,16)]
        print(r,[round(a,2) if isinstance(a,float) else a for a in v])
