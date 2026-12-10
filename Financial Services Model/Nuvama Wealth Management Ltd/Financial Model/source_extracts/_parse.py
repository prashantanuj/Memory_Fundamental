import re,sys
NUM=re.compile(r'^\(?-?[\d,]+\.\d+\)?$|^-$')
def pages_of(fn):
    t=open(fn,encoding="utf-8").read()
    return {int(p.split("=====")[0]):p.split("=====",1)[1] for p in t.split("=====PAGE ")[1:]}
def rows(text):
    out=[];lab=[];nums=[]
    for ln in text.split("\n"):
        s=ln.strip()
        if not s: continue
        if NUM.match(s):
            nums.append(s)
        else:
            if nums:
                out.append((" ".join(lab),nums)); lab=[];nums=[]
            lab.append(s)
    if nums: out.append((" ".join(lab),nums))
    return out
if __name__=="__main__":
    fn=sys.argv[1]; pg=pages_of(fn)
    for n in map(int,sys.argv[2:]):
        print(f"\n######## {fn} PAGE {n}")
        for l,nm in rows(pg[n]):
            print(f"{l[-90:]:90s} | {' ; '.join(nm)}")
