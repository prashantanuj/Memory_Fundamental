import sys,glob,re
sys.stdout.reconfigure(encoding='utf-8')
tag=sys.argv[1]; kws=sys.argv[2:]
for f in sorted(glob.glob(f"dump/{tag}_Q*.txt")):
    t=open(f,encoding="utf-8").read().split("======== PAGE ")[1:]
    res={}
    for p in t:
        n=int(p.split("\n")[0]); body=p.lower()
        for k in kws:
            if k.lower() in body: res.setdefault(k,[]).append(n)
    print(f.split('_')[-1][:-4],res)
