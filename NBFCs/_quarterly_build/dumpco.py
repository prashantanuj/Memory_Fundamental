import sys,glob,os,re,pymupdf
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from rows import page_rows
S=os.path.dirname(os.path.abspath(__file__))
folder=sys.argv[1]; tag=sys.argv[2]
os.makedirs(S+"/dump",exist_ok=True)
for f in sorted(glob.glob(f"D:/AI Work/NBFCs/{folder}/Q*PPT*/*.pdf")+glob.glob(f"D:/AI Work/NBFCs/{folder}/Quaterly PPT/*.pdf")):
    m=re.search(r"Q[1-4]\s?F[Y2]?\d\d",os.path.basename(f))
    q=m.group(0).replace(" ","") if m else os.path.basename(f)[:12]
    d=pymupdf.open(f)
    out=open(f"{S}/dump/{tag}_{q}.txt","w",encoding="utf-8")
    for i,pg in enumerate(d):
        rows=page_rows(pg)
        out.write(f"\n======== PAGE {i+1}\n"+"\n".join(rows)+"\n")
    out.close()
    print(q,len(d))
