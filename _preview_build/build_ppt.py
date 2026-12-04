import copy, openpyxl, statistics
from pptx import Presentation
from pptx.util import Inches as In, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from drivers import run, NIM, NIM_OVR

OUT='D:/AI Work/Result Preview/Q3FY27E/Q3FY27 Result Preview_Sunidhi04122026.pptx'
XL='D:/AI Work/Result Preview/Q3FY27E/Q3FY27E Result Preview.xlsx'
res=run(); wv=openpyxl.load_workbook(XL,data_only=True)
RED=RGBColor(0xD2,0x2B,0x20); HDRC=RGBColor(0xC0,0x39,0x2B); SEC=RGBColor(0xF2,0xDC,0xDB); TOT=RGBColor(0xEA,0xEA,0xEA)
WHITE=RGBColor(255,255,255); BLACK=RGBColor(0,0,0)

# values from the recalculated workbook
D=wv['Drivers']; row={D.cell(r,1).value:r for r in range(5,D.max_row+1) if D.cell(r,1).value}
Q={}
for x,e,d,c,imp in res:
    r=row[x['name']]
    Q[x['name']]=dict(loans=D[f'I{r}'].value,nii=D[f'K{r}'].value,opex=D[f'L{r}'].value,ppop=D[f'M{r}'].value,prov=D[f'N{r}'].value,pat=D[f'O{r}'].value,oi=D[f'D{r}'].value,note=D[f'P{r}'].value)
V=lambda x,m,q: x[(m,q)]
def gr(a,b): return None if not b or b<=0 else a/b-1
def pc(g,d=0):
    if g is None: return 'n.m.'
    return f'{g*100:+.{d}f}%'
def num(v): return f'({abs(v):,.0f})' if v<0 else f'{v:,.0f}'

def total(sel,m):
    return (sum(Q[x['name']][m] for x in sel), sum(x[({'ppop':'ppop'}.get(m,m),'Q3FY26')] for x in sel), sum(x[(m,'Q2FY27')] for x in sel))
allx=[x for x,*_ in res]
grp=lambda *g:[x for x in allx if x['group'] in g]
banks=[x for x in allx if x['kind']=='Bank']; nbfc=[x for x in allx if x['kind']=='NBFC']
NG=list(dict.fromkeys(x['group'] for x in nbfc))
def T(sel,m):
    a,b,c=total(sel,m); return a,gr(a,b),gr(a,c)

prs=Presentation('bu.pptx')
S=list(prs.slides)
layout=S[1].slide_layout
header_tbl=[s for s in S[1].shapes if s.shape_id==17][0]._element

def text(slide,x,y,w,h,paras,size=12,color=BLACK,bold=False,align=PP_ALIGN.LEFT,space=4,anchor=MSO_ANCHOR.TOP):
    tb=slide.shapes.add_textbox(In(x),In(y),In(w),In(h)); tf=tb.text_frame; tf.word_wrap=True
    tf.vertical_anchor=anchor
    for k in ('margin_left','margin_right'): setattr(tf,k,In(0.05))
    tf.margin_top=tf.margin_bottom=In(0.02)
    for i,p_ in enumerate(paras):
        o=p_ if isinstance(p_,dict) else {'t':p_}
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment=align; p.space_after=Pt(o.get('space',space))
        if o.get('bullet'):
            pPr=p._p.get_or_add_pPr(); pPr.set('marL',str(int(In(0.2)))); pPr.set('indent',str(-int(In(0.17))))
            bf=pPr.makeelement(qn('a:buFont'),{'typeface':'Arial'}); pPr.append(bf)
            bc=pPr.makeelement(qn('a:buChar'),{'char':'•'}); pPr.append(bc)
        runs=o['t'] if isinstance(o['t'],list) else [(o['t'],o.get('bold',bold))]
        for t,b in runs:
            r=p.add_run(); r.text=t; f=r.font; f.size=Pt(o.get('size',size)); f.bold=b; f.name='Calibri'
            f.color.rgb=o.get('color',color)
    return tb

def new(headline):
    s=prs.slides.add_slide(layout)
    for sh in list(s.placeholders): sh._element.getparent().remove(sh._element)
    s.shapes._spTree.append(copy.deepcopy(header_tbl))
    if headline: text(s,2.85,0.1,5.25,0.65,[headline],size=14,color=RED,bold=True,anchor=MSO_ANCHOR.MIDDLE)
    text(s,0.1,6.93,3.0,0.25,['Q3FY27 Results Preview'],size=9,color=RGBColor(0x59,0x59,0x59))
    return s

def table(s,x,y,widths,data,rowh=0.22,size=9,fills=None,bolds=None,aligns=None,merge_first=None):
    nr,nc=len(data),len(widths)
    gf=s.shapes.add_table(nr,nc,In(x),In(y),In(sum(widths)),In(rowh*nr)); t=gf.table
    tblPr=t._tbl.tblPr
    st=tblPr.find(qn('a:tableStyleId'))
    if st is not None: st.text='{5940675A-B579-460E-94D1-54222C63F5DA}'   # plain grid
    for a in ('bandRow','firstRow'): tblPr.set(a,'0')
    for j,w in enumerate(widths): t.columns[j].width=In(w)
    for i in range(nr):
        t.rows[i].height=In(rowh)
        for j in range(nc):
            c=t.cell(i,j); c.margin_left=c.margin_right=In(0.04); c.margin_top=c.margin_bottom=In(0)
            c.vertical_anchor=MSO_ANCHOR.MIDDLE
            val=data[i][j]; tf=c.text_frame; tf.word_wrap=True
            lines=val if isinstance(val,list) else [val]
            for k,line in enumerate(lines):
                p=tf.paragraphs[0] if k==0 else tf.add_paragraph()
                p.alignment=PP_ALIGN.CENTER if i==0 else (aligns[j] if aligns else PP_ALIGN.LEFT)
                if isinstance(val,list):
                    pPr=p._p.get_or_add_pPr(); pPr.set('marL',str(int(In(0.14)))); pPr.set('indent',str(-int(In(0.12))))
                    pPr.append(pPr.makeelement(qn('a:buChar'),{'char':'•'}))
                r=p.add_run(); r.text='' if line is None else str(line); f=r.font; f.size=Pt(size); f.name='Calibri'
                f.bold=(i==0) or bool(bolds and bolds.get((i,j),bolds.get((i,-1))))
                f.color.rgb=WHITE if i==0 else BLACK
            col=HDRC if i==0 else (fills.get(i) if fills else None)
            c.fill.solid(); c.fill.fore_color.rgb=col or WHITE
    return gf

R,Lf,Cn=PP_ALIGN.RIGHT,PP_ALIGN.LEFT,PP_ALIGN.CENTER

# ---------- title ----------
s1=S[0]
def settext(shape,new_):
    p=shape.text_frame.paragraphs[0]; p.runs[0].text=new_
    for r in p.runs[1:]: r._r.getparent().remove(r._r)
    for q in shape.text_frame.paragraphs[1:]: q._p.getparent().remove(q._p)
for sh in s1.shapes:
    if sh.shape_id==3:
        settext(sh,'Q3FY27 Results Preview: Banks & NBFCs'); sh.left=In(0.15); sh.width=In(9.7); sh.top=In(2.45)
    if sh.shape_id==7:
        settext(sh,'04 December 2026'); sh.left=In(7.9); sh.width=In(1.96); sh.text_frame.word_wrap=True; sh.text_frame.paragraphs[0].alignment=R
text(s1,0.4,3.55,9.2,0.8,['Growth stays strong; margins and deposit cost are the swing factors as the rate cycle turns'],size=18,color=BLACK,align=PP_ALIGN.CENTER)

# ---------- summary ----------
bp=T(banks,'pat'); bn=T(banks,'nii'); np_=T(nbfc,'pat'); nn=T(nbfc,'nii')
s=new('Q3FY27E: another quarter of double-digit profit growth')
data=[['Segment (Rs mn)','NII Q3E','YoY','QoQ','PPoP Q3E','YoY','QoQ','PAT Q3E','YoY','QoQ']]
fills={};bolds={}
segs=[('PSU Banks (9)',grp('Public Sector Banks')),('Private Banks (15)',grp('Private Sector Banks')),('Small Finance Banks (4)',grp('Small Finance Banks')),('All Banks (28)',banks)]+[(f'{g} ({len(grp(g))})',grp(g)) for g in NG]+[('All NBFCs (32)',nbfc)]
for lab,sel in segs:
    rr=[lab]
    for m in ('nii','ppop','pat'):
        a,y,q=T(sel,m); rr+=[num(a),pc(y),pc(q)]
    data.append(rr)
    if lab.startswith('All'): fills[len(data)-1]=TOT; bolds[(len(data)-1,-1)]=True
table(s,0.15,0.95,[2.2,0.98,0.6,0.6,0.98,0.6,0.6,0.98,0.6,0.6],data,rowh=0.27,size=10,fills=fills,bolds=bolds,aligns=[Lf]+[R]*9)
lowbase=['IndusInd Bank','RBL Bank','Bandhan Bank']
pv=grp('Private Sector Banks'); pvx=[x for x in pv if x['name'] not in lowbase]
text(s,0.15,4.85,9.7,1.9,[
 {'t':f"Banks: NII {pc(bn[1])} YoY / {pc(bn[2])} QoQ and PAT {pc(bp[1])} YoY / {pc(bp[2])} QoQ for the 28 banks covered.",'bullet':True},
 {'t':f"Private bank PAT {pc(T(pv,'pat')[1])} YoY is helped by a low base; excluding IndusInd, RBL and Bandhan it is {pc(T(pvx,'pat')[1])} YoY.",'bullet':True},
 {'t':f"NBFCs: NII {pc(nn[1])} YoY and PAT {pc(np_[1])} YoY / {pc(np_[2])} QoQ, led by microfinance (low base), vehicle, gold and diversified lenders; housing financiers lag (PAT {pc(T(grp('Housing Finance'),'pat')[1])} YoY).",'bullet':True},
 {'t':"Group totals add company figures whose NII and loan definitions differ in a few cases.",'bullet':True},
],size=12)

# ---------- sector view ----------
def NE(sel): return sum(D[f"T{row[x['name']]}"].value for x in sel)
def bullets(headline,sections):
    s=new(headline); paras=[]
    for h,bs in sections:
        paras.append({'t':h,'bold':True,'color':RED,'size':14,'space':3})
        paras+=[{'t':b,'bullet':True,'space':3} for b in bs]
    text(s,0.2,0.92,9.6,5.9,paras,size=12)
    return s
def lg_group(sel):
    a=sum(Q[x['name']]['loans'] for x in sel); b=sum(x[('loans','Q3FY26')] for x in sel); c=sum(x[('loans','Q2FY27')] for x in sel)
    return gr(a,b),gr(a,c)
by,bq=lg_group(banks); ny,nq=lg_group(nbfc)
bullets('Credit growth remains ahead of deposits; rates have turned up',[
 ('Credit and deposits (RBI data)',[
  'Bank credit grew 19.3% YoY to Rs231.1 trn as of 15-Nov-2026; deposits grew 16.4% to Rs280.5 trn, a gap of about 290 bps.',
  'Credit-deposit ratio at 82.4% (80.4% a year earlier; 81.4% in March 2026).',
  'As of 31-Oct non-food credit grew 19.3%: services 24.3% (loans to NBFCs 33.1%), industry 18.1%, agriculture 17.6%, personal loans 15.1%.',
  f'For our covered banks we build loan growth of about {by*100:.0f}% YoY and {bq*100:.1f}% QoQ; for NBFCs about {ny*100:.0f}% YoY and {nq*100:.1f}% QoQ (loan/AUM basis as reported by each company).']),
 ('Policy rate',[
  'RBI raised the repo rate by 50 bps to 6.00% on 04-Dec-2026, after a 25 bps hike in October, and retained its "calibrated tightening" stance.',
  'Repo-linked loan books reprice quickly, while deposit repricing follows with a lag; this should support bank margins in the near term.',
  'Fixed-rate lenders reliant on bank borrowing and market debt (several NBFCs and HFCs) face rising cost of funds with a slower pass-through.',
  'Treasury gains are likely to stay subdued as bond yields rise.',
  f"We assume a QoQ margin change of +{NIM['Private Sector Banks'][0]} bps for private banks, +{NIM['Public Sector Banks'][0]} bps for PSU banks, {NIM['Small Finance Banks'][0]} bps for SFBs and {max(v[0] for k,v in NIM.items() if 'Banks' not in k)} to {min(v[0] for v in NIM.values())} bps for non-banks (annualised, on loans); management commentary is the key monitorable." ]),
])
bullets('Core income drives the quarter; watch margins and asset quality',[
 ('Net interest income and margins',[
  'NII growth is mainly volume-led, with a modest rate-hike effect: margins up for banks led by private lenders, down for SFBs and most NBFCs.',
  f'The margin assumption adds about Rs {NE(banks):,.0f} mn ({NE(banks)/total(banks,"pat")[0]*100:.1f}%) to bank PAT and takes about Rs {-NE(nbfc):,.0f} mn ({-NE(nbfc)/total(nbfc,"pat")[0]*100:.1f}%) off NBFC PAT in Q3.',
  'Credit growth above deposit growth keeps competition for deposits high; CASA ratio and bulk-deposit reliance need to be tracked.']),
 ('Other income and operating cost',[
  'Where Q2FY27 other income was unusually high or low, we use a three-quarter median or a stated adjustment instead of extrapolating it.',
  'Q3 includes the festive season: fee income and disbursements should be seasonally supportive, with some pick-up in business-linked costs.']),
 ('Asset quality',[
  'Credit cost is generally built on the average of Q1 and Q2FY27, with company-specific adjustments where a quarter was unusual.',
  'Monitor farm-loan slippages (seasonal), unsecured retail and microfinance collections, and MSME stress as rates rise.',
  'Gold lenders: a fall in gold prices raises margin-call and auction risk; watch LTVs, auctions and growth.',
  'Impact of the transition to expected-credit-loss provisioning remains a medium-term item for banks.']),
])

# ---------- profit growth ----------
def movers(sel,n):
    v=[(x['name'],gr(Q[x['name']]['pat'],x[('pat','Q3FY26')]),Q[x['name']]['pat']) for x in sel]
    v=[a for a in v if a[1] is not None]; v.sort(key=lambda a:-a[1]); return v[:n],v[::-1][:n]
s=new('Profit growth: leaders and laggards (PAT, YoY)')
for k,(lab,sel) in enumerate((('Banks',banks),('NBFCs',nbfc))):
    top,bot=movers(sel,7)
    for j,(h,lst) in enumerate((('fastest growth',top),('slowest growth',bot))):
        data=[[f'{lab}: {h}','PAT Q3E (Rs mn)','YoY']]+[[a,num(c),pc(b)] for a,b,c in lst]
        table(s,0.15+k*4.9,1.05+j*2.75,[2.7,1.15,0.85],data,rowh=0.27,size=10,aligns=[Lf,R,R])
text(s,0.15,6.45,9.7,0.35,['Very high growth rates (e.g. IndusInd, Jana, Equitas) reflect a depressed year-ago quarter. Loss-making base quarters are shown as n.m. and excluded.'],size=9)

# ---------- estimate tables ----------
def est_slides(title_,sel,per,total_label):
    chunks=[sel[i:i+per] for i in range(0,len(sel),per)]
    for ci,ch in enumerate(chunks):
        s=new(f'{title_}: Q3FY27E estimates'+(f' ({ci+1}/{len(chunks)})' if len(chunks)>1 else ''))
        data=[['Company Name','Parameter','Q3FY27E','Q3FY26','YoY (%)','Q2FY27','QoQ (%)']]; fills={}; bolds={}; spans=[]
        def add(label,vals,fill=None,bold=False):
            spans.append(len(data))
            for k,p in enumerate(('NII','PPP','PAT')):
                a,b,c=vals[k]
                data.append([label if k==0 else '',p,num(a),num(b),pc(gr(a,b),1),num(c),pc(gr(a,c),1)])
                if fill: fills[len(data)-1]=fill
                if bold: bolds[(len(data)-1,-1)]=True
                bolds[(len(data)-1,0)]=True
        for x in ch:
            n=x['name']
            add(n,[(Q[n][m],x[(m,'Q3FY26')],x[(m,'Q2FY27')]) for m in ('nii','ppop','pat')])
        if ci==len(chunks)-1 and total_label:
            add(total_label,[total(sel,m) for m in ('nii','ppop','pat')],TOT,True)
        gf=table(s,0.15,0.9,[2.65,0.9,1.3,1.3,1.1,1.3,1.15],data,rowh=min(0.235,5.65/len(data)),size=10,fills=fills,bolds=bolds,aligns=[Lf,Lf,R,R,R,R,R])
        for i in spans:
            c=gf.table.cell(i,0); txt=c.text
            c.merge(gf.table.cell(i+2,0))
            # keep a single paragraph after merging
            tf=c.text_frame
            for p in tf.paragraphs[1:]: p._p.getparent().remove(p._p)
        text(s,0.15,6.62,7,0.22,['Rs mn. n.m. = prior-period base zero or negative.'],size=8)
# chunk sizes keep every table within one slide, including the total block
est_slides('Public Sector Banks',grp('Public Sector Banks'),5,'PSU Banks Total')
est_slides('Private Sector Banks',grp('Private Sector Banks'),6,'Private Banks Total')
est_slides('Small Finance Banks',grp('Small Finance Banks'),6,'SFB Total')
est_slides('Diversified NBFCs',grp('Diversified NBFCs'),6,'Diversified Total')
est_slides('Gold & Vehicle Finance',grp('Gold Finance','Vehicle Finance'),6,None)
est_slides('Housing Finance',grp('Housing Finance'),7,'Housing Finance Total')
est_slides('MSME, Microfinance & Cards',grp('MSME Finance','Microfinance','Credit Cards'),6,None)

# ---------- assumptions / remarks ----------
MON={
 'State Bank of India':'NIM trajectory after the rate hikes, deposit growth and treasury income.',
 'Bank of Baroda':'Recovery in margins, deposit mix and normalised treasury income after the Q2 spike.',
 'Punjab National Bank':'Sustainability of very low credit cost and recoveries.',
 'Canara Bank':'Dependence on other income and recoveries; CD ratio.',
 'Union Bank of India':'Loan growth pick-up, CASA and margin trend.',
 'Bank of India':'Margin trend and deposit accretion against fast loan growth.',
 'Indian Bank':'Provision level after the Q2 spike; slippages.',
 'Central Bank of India':'Core margin, other income and tax rate.',
 'Bank of Maharashtra':'Whether high growth sustains with stable deposit cost.',
 'HDFC Bank':'Loan growth versus deposit growth, CD ratio and NIM.',
 'ICICI Bank':'Loan growth momentum, NIM and credit cost normalisation.',
 'Axis Bank':'NIM, deposit growth and retail unsecured slippages.',
 'Kotak Mahindra Bank':'CASA trend, NIM and unsecured loan growth.',
 'IndusInd Bank':'Pace of balance-sheet recovery, deposits and credit cost.',
 'Yes Bank':'RoA improvement, deposit cost and fee income.',
 'Federal Bank':'NIM, fee income and growth in higher-yielding segments.',
 'RBL Bank':'Deployment of new capital, growth mix and credit cost.',
 'Bandhan Bank':'Microfinance collections and credit cost.',
 'Karur Vysya Bank':'Margin sustenance and gold-loan growth.',
 'City Union Bank':'Growth, margin and durability of other income.',
 'South Indian Bank':'Margin and asset-quality trend with faster growth.',
 'Karnataka Bank':'Sustenance of margin and low provisions.',
 'Tamilnad Mercantile Bank':'Growth with stable asset quality.',
 'DCB Bank':'Cost ratio, margin and capital position.',
 'Equitas Small Finance Bank':'Microfinance stress normalisation and deposit cost.',
 'Ujjivan Small Finance Bank':'Credit cost, secured-loan mix and deposit cost.',
 'Jana Small Finance Bank':'Microfinance collections and secured-loan growth.',
 'Utkarsh Small Finance Bank':'Return to profit and capital adequacy.',
 'Bajaj Finance':'AUM growth, credit cost and cost of funds.',
 'Tata Capital':'Credit cost and growth in retail and SME.',
 'Cholamandalam Inv & Fin':'Vehicle-finance demand, stage-3 assets and cost of funds.',
 'L&T Finance':'Retailisation, credit cost and unsecured collections.',
 'Aditya Birla Capital':'Lending growth, margin and capital deployment.',
 'HDB Financial Services':'Credit cost in vehicle and unsecured books.',
 'Piramal Finance':'Credit cost, tax rate and legacy book run-down.',
 'IIFL Finance':'Gold-loan momentum, assignment income and capital.',
 'Poonawalla Fincorp':'New-product growth, operating leverage and credit cost.',
 'Capri Global Capital':'Gold and MSME growth; cost ratio.',
 'Jio Financial Services':'Scale-up of the lending book and fee businesses.',
 'Northern Arc Capital':'Credit cost in microfinance and MSME exposures.',
 'Muthoot Finance':'Gold price, LTV, auctions and growth.',
 'Manappuram Finance':'Gold-loan growth and yields; microfinance subsidiary is outside standalone numbers.',
 'Bajaj Housing Finance':'Spread under rising rates and balance-transfer pressure.',
 'LIC Housing Finance':'Spread, disbursement pick-up and sustainability of write-backs.',
 'PNB Housing Finance':'Affordable and emerging-markets growth; recoveries.',
 'Can Fin Homes':'Spread and disbursement growth.',
 'Aadhar Housing Fin':'Disbursements, spread and early delinquencies.',
 'Aavas Financiers':'Spread compression and disbursement growth.',
 'Home First Finance':'AUM growth, spread and early-bucket delinquencies.',
 'Aptus Value Housing':'Growth, spread and credit cost.',
 'India Shelter Finance':'AUM growth, spread and assignment income.',
 'Sammaan Capital':'Write-backs, funding cost and capital.',
 'Repco Home Finance':'Growth pick-up and operating cost.',
 'Five-Star Business Fin':'Collections, credit cost and growth pick-up.',
 'Shriram Finance':'AUM growth, margin and credit cost.',
 'M & M Financial Services':'Rural collections, credit cost and margin.',
 'Sundaram Finance':'Vehicle demand, margin and asset quality.',
 'CreditAccess Grameen':'Collections and pace of credit-cost normalisation.',
 'Satin Creditcare':'Collections, credit cost and other income.',
 'SBI Card':'Credit cost, card spends and revolver share.',
}
assert set(MON)=={x['name'] for x in allx}, set(MON)^{x['name'] for x in allx}
def direction(g):
    if g is None: return 'not comparable'
    if abs(g)<0.005: return 'be flat'
    return f"{'grow' if g>0 else 'decline'} {abs(g)*100:.0f}%"
def dict_bps(x): return NIM_OVR.get(x["name"],NIM[x["group"]][0])
def remarks(x):
    n=x['name']; q=Q[n]; bank=x['kind']=='Bank'
    lab='Loans' if bank else ('AUM' if 'AUM' in x['basis'] else ('Receivables' if x['basis']=='Receivables' else 'Loans'))
    out=[f"{lab}: {pc(gr(q['loans'],x[('loans','Q3FY26')]))} YoY, {pc(gr(q['loans'],x[('loans','Q2FY27')]),1)} QoQ."]
    ny,nq=gr(q['nii'],x[('nii','Q3FY26')]),gr(q['nii'],x[('nii','Q2FY27')])
    if q['nii']>0 and ny is not None:
        bps=D[f"C{row[n]}"].value
        if not isinstance(bps,(int,float)): bps=dict_bps(x)
        nimtxt=f"NIM {bps:+.0f} bps QoQ assumed" if bps else "no NIM change assumed"
        out.append(f"NII to {direction(ny)} YoY ({pc(nq)} QoQ); {nimtxt}.")
    else: out.append(f"NII expected at Rs {num(q['nii'])} mn; other income carries the P&L.")
    py=gr(q['ppop'],x[('ppop','Q3FY26')])
    out.append(f"PPoP Rs {num(q['ppop'])} mn ({pc(py)} YoY); other income Rs {num(q['oi'])} mn vs Rs {num(x[('total','Q2FY27')]-x[('nii','Q2FY27')])} mn in Q2." if abs(q['oi'])>1 else f"PPoP Rs {num(q['ppop'])} mn ({pc(py)} YoY).")
    p=q['prov']; p2=x[('prov','Q2FY27')]
    avg=(q['loans']+x[('loans','Q2FY27')])/2
    if p>=0: out.append(f"Provisions Rs {num(p)} mn (credit cost ~{p*4/avg*100:.1f}% annualised) vs Rs {num(p2)} mn in Q2.")
    else: out.append(f"Net write-back of Rs {abs(p):,.0f} mn vs Rs {abs(p2):,.0f} mn in Q2.")
    pat=q['pat']; y,qq=gr(pat,x[('pat','Q3FY26')]),gr(pat,x[('pat','Q2FY27')])
    if pat<0: out.append(f"Net loss estimated at Rs {abs(pat):,.0f} mn (Q2: loss of Rs {abs(x[('pat','Q2FY27')]):,.0f} mn).")
    else: out.append(f"Net profit estimated to {direction(y)} YoY ({pc(qq)} QoQ) to Rs {pat:,.0f} mn.")
    if q['note']: out.append(f"Adjustment: {q['note']}.")
    out.append(f"Monitor: {MON[n]}")
    return out
def rem_slides(title_,sel,per=5):
    chunks=[sel[i:i+per] for i in range(0,len(sel),per)]
    for ci,ch in enumerate(chunks):
        s=new(f'{title_}: assumptions / remarks'+(f' ({ci+1}/{len(chunks)})' if len(chunks)>1 else ''))
        data=[['Company','Assumptions / Remarks']]+[[x['name'],remarks(x)] for x in ch]
        table(s,0.15,0.86,[1.55,8.15],data,rowh=0.24,size=9,bolds={(i,0):True for i in range(1,len(data))})
        gt=s.shapes[-1].table
        for i in range(1,len(data)): gt.rows[i].height=In(1.12)
rem_slides('Public Sector Banks',grp('Public Sector Banks'))
rem_slides('Private Sector Banks',grp('Private Sector Banks'))
rem_slides('Small Finance Banks',grp('Small Finance Banks'))
rem_slides('Diversified NBFCs',grp('Diversified NBFCs'))
rem_slides('Gold & Vehicle Finance',grp('Gold Finance','Vehicle Finance'))
rem_slides('Housing Finance',grp('Housing Finance'))
rem_slides('MSME, Microfinance & Cards',grp('MSME Finance','Microfinance','Credit Cards'))

# ---------- valuation ----------
Vw=wv['Valuation']; vals={}
for r in range(5,Vw.max_row+1):
    n=Vw.cell(r,1).value
    vals[n]=[Vw.cell(r,c).value for c in range(2,13)]
def f(v,kind):
    if not isinstance(v,(int,float)): return '-'
    return {'p':f'{v:,.0f}','x':f'{v:.2f}','%':f'{v*100:.1f}','u':f'{v*100:+.0f}%'}[kind]
def val_slides(title_,sel,per):
    chunks=[sel[i:i+per] for i in range(0,len(sel),per)]
    for ci,ch in enumerate(chunks):
        s=new(f'{title_}: valuation'+(f' ({ci+1}/{len(chunks)})' if len(chunks)>1 else ''))
        data=[['Company','CMP (Rs)','TP (Rs)','Upside','ABV FY27E','ABV FY28E','P/ABV FY27E','P/ABV FY28E','ROAA % FY27E','ROAA % FY28E','ROAE % FY27E','ROAE % FY28E']]
        fills={};last=None
        for x in ch:
            if x['group']!=last:
                last=x['group']; data.append([last]+['']*11); fills[len(data)-1]=SEC
            v=vals[x['name']]
            data.append([x['name']]+[f(v[i],k) for i,k in enumerate(['p','p','u','p','p','x','x','%','%','%','%'])])
        table(s,0.1,0.9,[2.2]+[0.69]*7+[0.69]*4,data,rowh=min(0.24,5.55/len(data)),size=9,fills=fills,aligns=[Lf]+[R]*11,bolds={(i,0):True for i in fills})
        text(s,0.1,6.6,9.7,0.25,['Prices, targets and estimates as per our valuation file dated 02-Dec-2026; they do not reflect any price move after the 04-Dec policy. "-" = not set / not available.'],size=8)
val_slides('Banks',banks,16)
val_slides('NBFCs',nbfc,16)

# drop template content slides 2-5 and move the disclaimer to the end
lst=prs.slides._sldIdLst; ids=list(lst)
for el in ids[1:5]:
    prs.part.drop_rel(el.get(qn('r:id'))); lst.remove(el)
disc=ids[5]; lst.remove(disc); lst.append(disc)
for sh in prs.slides[-1].shapes:
    if sh.has_text_frame:
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                r.text=r.text.replace('07-04-2026','04-12-2026')
            if '07-04-2026' in ''.join(r.text for r in p.runs):
                j=''.join(r.text for r in p.runs).replace('07-04-2026','04-12-2026'); p.runs[0].text=j
                for r in p.runs[1:]: r._r.getparent().remove(r._r)
prs.save(OUT)
import os
d=[sh for sh in prs.slides[-1].shapes if sh.has_text_frame]
print('slides',len(prs.slides),'size MB',round(os.path.getsize(OUT)/1e6,2),[p.text for sh in d for p in sh.text_frame.paragraphs if 'Date' in p.text])
