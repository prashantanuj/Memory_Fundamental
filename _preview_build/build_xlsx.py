import os, datetime, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from drivers import run, OVR, NIM, NIM_OVR
OUT='D:/AI Work/Result Preview/Q3FY27E/Q3FY27E Result Preview.xlsx'
VAL='D:/AI Work/Valuation Update/Banks and NBFC Valuation Estimates.xlsx'
res=run()
VDATE=datetime.datetime.fromtimestamp(os.path.getmtime(VAL)).strftime('%d-%b-%Y')

F='Calibri'
BLUE=Font(name=F,size=10,color='0000FF'); BLK=Font(name=F,size=10); BLD=Font(name=F,size=10,bold=True)
HDR=Font(name=F,size=10,bold=True,color='FFFFFF'); TTL=Font(name=F,size=13,bold=True,color='C00000')
RED=PatternFill('solid',fgColor='C0392B'); SEC=PatternFill('solid',fgColor='F2DCDB'); TOT=PatternFill('solid',fgColor='EDEDED')
thin=Side(style='thin',color='BFBFBF'); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
CEN=Alignment(horizontal='center',vertical='center',wrap_text=True)
NUM='#,##0;(#,##0);-'; PCT='0.0%;(0.0%);0.0%'
def put(ws,r,c,v,font=BLK,fmt=None,fill=None,al=None,box=True):
    x=ws.cell(r,c,v); x.font=font
    if fmt: x.number_format=fmt
    if fill: x.fill=fill
    if al: x.alignment=al
    if box: x.border=BOX
    return x
def header(ws,r,labels):
    for i,h in enumerate(labels,1): put(ws,r,i,h,HDR,fill=RED,al=CEN)
def widths(ws,w):
    for i,v in enumerate(w,1): ws.column_dimensions[L(i)].width=v
def title(ws,t,sub):
    put(ws,1,1,t,TTL,box=False); put(ws,2,1,sub,Font(name=F,size=9,italic=True),box=False)

wb=openpyxl.Workbook()
shB=wb.active; shB.title='Banks Preview'
shN=wb.create_sheet('NBFC Preview'); D=wb.create_sheet('Drivers'); I=wb.create_sheet('Inputs')
RA=wb.create_sheet('Rate Assumptions',2); V=wb.create_sheet('Valuation'); C=wb.create_sheet('Model Check'); N=wb.create_sheet('Notes')

# ---------- Inputs ----------
title(I,'Reported actuals used (Rs mn)','Blue = value taken from the company model (Quarterly tab). Loans basis differs by company - see column C.')
mets=[('loans','Loans / AUM'),('nii','NII'),('total','Total income'),('ppop','PPOP'),('prov','Provisions'),('pat','PAT')]
qs=['Q3FY26','Q1FY27','Q2FY27']
header(I,4,['Company','Group','Loan basis']+[f'{lab} {q}' for _,lab in mets for q in qs]+['Source model'])
col={}
for j,(m,_) in enumerate(mets):
    for k,q in enumerate(qs): col[(m,q)]=L(4+j*3+k)
row={}
for i,(x,e,d,c,imp) in enumerate(res):
    r=5+i; row[x['name']]=r
    put(I,r,1,x['name']); put(I,r,2,x['group']); put(I,r,3,x['basis'])
    for m,_ in mets:
        for q in qs:
            v=x[(m,q)]
            put(I,r,openpyxl.utils.column_index_from_string(col[(m,q)]),round(v,2),BLUE,NUM)
    put(I,r,22,x['path'].replace('/','\\'),Font(name=F,size=9))
widths(I,[30,22,14]+[11]*18+[90]); I.freeze_panes='B5'

# ---------- Drivers ----------
title(D,'Q3FY27E drivers (Rs mn) - change the blue cells; all preview sheets update',
      'Loan growth = average of 3-quarter run-rate and model FY27E growth. NII = Q2 NII grown with average loans, plus NIM change (bps) on average loans for one quarter. Credit cost = average of Q1/Q2, annualised on loans.')
header(D,4,['Company','Loan growth QoQ','NIM change QoQ (bps)','Other income','Opex base','Opex growth QoQ','Credit cost (ann.)','Tax rate',
            'Loans Q3FY27E','Avg-loan growth used','NII Q3FY27E','Opex Q3FY27E','PPOP Q3FY27E','Provisions Q3FY27E','PAT Q3FY27E',
            'Judgement / adjustment','Ref: 3Q run-rate','Ref: model FY27E implied','NIM effect on NII','NIM effect on PAT'])
for x,e,d,c,imp in res:
    n=x['name']; r=row[n]
    put(D,r,1,n)
    for k,(key,fmt) in enumerate([('lg',PCT),(None,PCT),('oi',NUM),('opb',NUM),('opg',PCT),('cc','0.00%;(0.00%);0.00%'),('tax',PCT)]):
        if key is None:
            gi=list(NIM).index(x['group'])
            if n in NIM_OVR: put(D,r,3,NIM_OVR[n],BLUE,'+0;-0;0')
            else: put(D,r,3,f"='Rate Assumptions'!B{5+gi}",BLK,'+0;-0;0')
        else: put(D,r,2+k,round(d[key],6),BLUE,fmt)
    g=lambda m,q: f"Inputs!{col[(m,q)]}{r}"
    L1,L2,n2=g('loans','Q1FY27'),g('loans','Q2FY27'),g('nii','Q2FY27')
    f=[(f"={L2}*(1+B{r})",NUM),
       (f"=IF({n2}>0,MIN(({L2}+I{r})/({L1}+{L2})-1,B{r}+0.01),0)",PCT),
       (f"={n2}*(1+J{r})+C{r}/10000*({L2}+I{r})/2/4",NUM),
       (f"=E{r}*(1+F{r})",NUM),
       (f"=K{r}+D{r}-L{r}",NUM),
       (f"=G{r}*({L2}+I{r})/2/4",NUM),
       (f"=IF(M{r}>N{r},(M{r}-N{r})*(1-H{r}),M{r}-N{r})",NUM)]
    for k,(fx,fmt) in enumerate(f): put(D,r,9+k,fx,BLK,fmt)
    put(D,r,19,f"=C{r}/10000*({L2}+I{r})/2/4",BLK,NUM)
    put(D,r,20,f"=IF(M{r}>N{r},S{r}*(1-H{r}),S{r})",BLK,NUM)
    notes=[]
    if 'why' in d: notes.append(d['why'])
    if d.get('oi_flag') and 'oi' not in OVR.get(n,({},''))[0]: notes.append('Q2 other income unusual: 3-quarter median used')
    if d.get('opex_flag') and 'opb' not in OVR.get(n,({},''))[0]: notes.append('Q2 opex unusual: 3-quarter median used')
    put(D,r,16,'; '.join(notes))
    put(D,r,17,round(d['run'],6),BLUE,PCT); put(D,r,18,None if d['mod'] is None else round(d['mod'],6),BLUE,PCT)
widths(D,[30,10,12,11,11,10,10,9,13,11,12,11,12,12,12,70,10,12,11,11]); D.freeze_panes='B5'; D.row_dimensions[4].height=42

# ---------- Rate assumptions ----------
title(RA,'Margin assumption for the repo hikes (+25 bps Oct-2026, +50 bps 04-Dec-2026)','Blue bps = house assumption for the QoQ change in annualised NII / loans in Q3FY27; change it here to flow through. Not derived from company disclosures.')
header(RA,4,['Group','NIM change (bps)','NII effect (Rs mn)','PAT effect (Rs mn)','PAT effect (% of PAT Q3E)','Reasoning'])
last_=4+len(res)
for i,(g_,(bps,why)) in enumerate(NIM.items()):
    r=5+i
    put(RA,r,1,g_); put(RA,r,2,bps,BLUE,'+0;-0;0')
    rng=f'Inputs!$B$5:$B${last_}'
    put(RA,r,3,f'=SUMIF({rng},A{r},Drivers!$S$5:$S${last_})',BLK,NUM)
    put(RA,r,4,f'=SUMIF({rng},A{r},Drivers!$T$5:$T${last_})',BLK,NUM)
    put(RA,r,5,f'=D{r}/SUMIF({rng},A{r},Drivers!$O$5:$O${last_})',BLK,PCT)
    put(RA,r,6,why)
put(RA,6+len(NIM),1,'Sammaan Capital is set to nil on the Drivers sheet (negative NII, low visibility).',Font(name=F,size=9,italic=True),box=False)
widths(RA,[28,16,18,18,22,60])

# ---------- Preview sheets ----------
est_ref={'NII':('K','nii'),'PPP':('M','ppop'),'PAT':('O','pat')}
pos={}   # name -> (sheet title, first row)
def preview(ws,kind,groups,grand):
    title(ws,f"Q3FY27E {'Banks' if kind=='Bank' else 'NBFC'} Result Preview",'Rs mn. Q3FY27E from Drivers sheet; actuals from Inputs sheet. n.m. = prior-period base is zero or negative.')
    for c_,h in enumerate(['Company Name','Parameter','Q3FY27E','Q3FY26','YoY','Q2FY27','QoQ'],1):
        put(ws,3,c_,h,HDR,fill=RED,al=CEN)
    for c_,h in enumerate(['','','(Rs mn)','(Rs mn)','(%)','(Rs mn)','(%)'],1):
        put(ws,4,c_,h,HDR,fill=RED,al=CEN)
    r=5; totals=[]
    def yoy(r,fill=None,font=BLK):
        put(ws,r,5,f'=IF(D{r}>0,C{r}/D{r}-1,"n.m.")',font,PCT,fill,Alignment(horizontal='right'))
        put(ws,r,7,f'=IF(F{r}>0,C{r}/F{r}-1,"n.m.")',font,PCT,fill,Alignment(horizontal='right'))
    def block(label,refrows):
        nonlocal r
        start=r
        for p in ('NII','PPP','PAT'):
            put(ws,r,1,label if p=='NII' else None,BLD,fill=TOT); put(ws,r,2,p,BLD,fill=TOT)
            for c_ in (3,4,6):
                put(ws,r,c_,'='+'+'.join(f'{L(c_)}{s+["NII","PPP","PAT"].index(p)}' for s in refrows),BLD,NUM,TOT)
            yoy(r,TOT,BLD); r+=1
        return start
    for grp,label in groups:
        for c_ in range(1,8): put(ws,r,c_,grp if c_==1 else None,BLD,fill=SEC)
        r+=1; starts=[]
        for x,e,d,c,imp in res:
            if x['group']!=grp: continue
            n=x['name']; ir=row[n]; starts.append(r); pos[n]=(ws.title,r)
            for p in ('NII','PPP','PAT'):
                dc,m=est_ref[p]
                put(ws,r,1,n if p=='NII' else None,BLD); put(ws,r,2,p)
                put(ws,r,3,f'=Drivers!{dc}{ir}',BLK,NUM)
                put(ws,r,4,f'=Inputs!{col[(m,"Q3FY26")]}{ir}',BLK,NUM)
                put(ws,r,6,f'=Inputs!{col[(m,"Q2FY27")]}{ir}',BLK,NUM)
                yoy(r); r+=1
        totals.append(block(label,starts))
    block(grand,totals)
    widths(ws,[30,11,13,13,10,13,10]); ws.freeze_panes='C5'
    ws.print_title_rows='3:4'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.sheet_properties.pageSetUpPr.fitToPage=True
preview(shB,'Bank',[('Public Sector Banks','PSU Banks Total'),('Private Sector Banks','Private Banks Total'),('Small Finance Banks','SFB Total')],'All Banks Total')
NG=[g for g in dict.fromkeys(x['group'] for x,*_ in res if x['kind']=='NBFC')]
preview(shN,'NBFC',[(g,f'{g} Total') for g in NG],'All NBFC Total')

# ---------- Valuation ----------
title(V,'Valuation snapshot',f'CMP, target price, ABV and return ratios as per the valuation estimates workbook (file saved {VDATE}). Blank target price = none set.')
header(V,4,['Company','CMP (Rs)','Target price (Rs)','Upside','ABV FY27E','ABV FY28E','P/ABV FY27E','P/ABV FY28E','ROAA FY27E','ROAA FY28E','ROAE FY27E','ROAE FY28E'])
r=5; last=None
for x,e,d,c,imp in res:
    if x['group']!=last:
        last=x['group']
        for c_ in range(1,13): put(V,r,c_,last if c_==1 else None,BLD,fill=SEC)
        r+=1
    put(V,r,1,x['name'])
    for c_,k,fmt in [(2,'cmp','#,##0.0'),(3,'tp','#,##0'),(5,'abvFY27','#,##0.0'),(6,'abvFY28','#,##0.0'),(9,'roaFY27',PCT),(10,'roaFY28',PCT),(11,'roeFY27',PCT),(12,'roeFY28',PCT)]:
        v=e.get(k); put(V,r,c_,v if isinstance(v,(int,float)) else None,BLUE,fmt)
    put(V,r,4,f'=IF(AND(ISNUMBER(C{r}),ISNUMBER(B{r})),C{r}/B{r}-1,"-")',BLK,PCT,al=Alignment(horizontal='right'))
    put(V,r,7,f'=IF(N(E{r})>0,B{r}/E{r},"-")',BLK,'0.00"x"',al=Alignment(horizontal='right'))
    put(V,r,8,f'=IF(N(F{r})>0,B{r}/F{r},"-")',BLK,'0.00"x"',al=Alignment(horizontal='right'))
    r+=1
widths(V,[30,10,12,9,11,11,11,11,11,11,11,11]); V.freeze_panes='B5'

# ---------- Model check ----------
title(C,'Cross-check: preview estimate vs what the FY27E model implies for Q3','Model-implied Q3 = (model FY27E - Q1 actual - Q2 actual) / 2. Review rows where PAT differs by more than 15%.')
header(C,4,['Company','Model FY27E NII','Model FY27E PPOP','Model FY27E PAT','Implied Q3 NII','Implied Q3 PPOP','Implied Q3 PAT','NII est. vs implied','PPOP est. vs implied','PAT est. vs implied','Flag'])
for x,e,d,c,imp in res:
    n=x['name']; r=row[n]; put(C,r,1,n)
    for k,m in enumerate(('nii','ppop','pat')):
        v=e.get(m+'FY27'); put(C,r,2+k,None if v is None else round(v,2),BLUE,NUM)
        put(C,r,5+k,f'=IF(ISNUMBER({L(2+k)}{r}),({L(2+k)}{r}-Inputs!{col[(m,"Q1FY27")]}{r}-Inputs!{col[(m,"Q2FY27")]}{r})/2,"-")',BLK,NUM)
        dc=est_ref[{'nii':'NII','ppop':'PPP','pat':'PAT'}[m]][0]
        put(C,r,8+k,f'=IF(N({L(5+k)}{r})>0,Drivers!{dc}{r}/{L(5+k)}{r}-1,"n.m.")',BLK,PCT,al=Alignment(horizontal='right'))
    put(C,r,11,f'=IF(ISNUMBER(J{r}),IF(ABS(J{r})>0.15,"REVIEW",""),"REVIEW")',BLD)
widths(C,[30]+[13]*9+[9]); C.freeze_panes='B5'; C.row_dimensions[4].height=30

# ---------- Notes ----------
title(N,'Method and caveats','')
notes=[
 'These are model-based preview estimates made on 04-Dec-2026, before the quarter has closed and before any Q3FY27 business updates.',
 'Coverage: 28 banks and 32 NBFCs for which a company model exists.',
 'Repo rate: raised 25 bps in Oct-2026 and 50 bps on 04-Dec-2026 (to 6.00%). A margin change is assumed by group (Rate Assumptions sheet); override a company in Drivers column C.',
 'Definitions differ: Cholamandalam NII = net income (total income less finance cost); SBI Card NII = interest income less finance cost; Jio loans = Jio Credit AUM.',
 'IIFL Finance quarterly figures are consolidated while the annual model is standalone.',
 'Tata Capital: model FY27E is not comparable with the consolidated quarterly (H1 is already 69% of FY27E), so the model check is not meaningful.',
 'Canara Bank: model FY27E PAT looks low against H1 actuals; the model needs a revisit.',
 'Bank of Baroda: Q1FY27 PAT is unusually low and Q2FY27 had a treasury spike; treat QoQ comparisons with care.',
 'LIC Housing Finance: actuals read from the Result Update copy of the model; the NBFCs Model copy lacks Q2FY27.',
 'Sammaan Capital (negative NII, write-backs) and Utkarsh SFB (loss-making) have low earnings visibility.',
 'Aditya Birla Capital: Q2FY27 other income included subsidiary dividend, hence the QoQ fall in estimated PAT.',
 'Group totals simply add companies and mix the definitions above.',
]
for i,t in enumerate(notes):
    put(N,3+i,1,f'{i+1}. {t}',al=Alignment(wrap_text=True,vertical='top'),box=False)
N.column_dimensions['A'].width=150
for ws in wb.worksheets:
    ws.sheet_view.showGridLines=False
    if ws.title not in ('Banks Preview','NBFC Preview'):
        ws.page_setup.orientation='landscape'; ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.fitToHeight=0
os.makedirs(os.path.dirname(OUT),exist_ok=True)
wb.save(OUT)

# ---------- recalc in Excel and verify ----------
import win32com.client
xl=win32com.client.DispatchEx('Excel.Application'); xl.Visible=False; xl.DisplayAlerts=False
try:
    w=xl.Workbooks.Open(os.path.abspath(OUT)); xl.CalculateFull(); w.Worksheets(1).Activate(); w.Save(); w.Close()
finally:
    xl.Quit()
wv=openpyxl.load_workbook(OUT,data_only=True)
errs=[(ws.title,c.coordinate,c.value) for ws in wv.worksheets for rw in ws.iter_rows() for c in rw if isinstance(c.value,str) and c.value.startswith('#')]
mx=0
for x,e,d,c,imp in res:
    r=row[x['name']]
    for dc,m in (('K','nii'),('M','ppop'),('O','pat')):
        mx=max(mx,abs(wv['Drivers'][f'{dc}{r}'].value-c[m]))
print('errors',errs[:5],len(errs),'max diff vs python (Rs mn)',round(mx,2))
for s in ('Banks Preview','NBFC Preview'):
    ws=wv[s]
    for rw in ws.iter_rows(values_only=True):
        if rw[0] and 'Total' in str(rw[0]): i=1
    for r in range(5,ws.max_row+1):
        a=ws.cell(r,1).value
        if a and 'Total' in a:
            for k in range(3): print(s[:4],a,[ws.cell(r+k,2).value, round(ws.cell(r+k,3).value), ws.cell(r+k,5).value, ws.cell(r+k,7).value])
print('REVIEW:',[(wv['Model Check'].cell(r,1).value, wv['Model Check'].cell(r,10).value) for r in range(5,65) if wv['Model Check'].cell(r,11).value=='REVIEW'])
print('VDATE',VDATE)
