import sys
sys.stdout.reconfigure(encoding='utf-8')
f=sys.argv[1]; want={int(x) for x in sys.argv[2].split(',')}
mx=int(sys.argv[3]) if len(sys.argv)>3 else 3000
t=open(f,encoding="utf-8").read().split("======== PAGE ")
for p in t[1:]:
    n=int(p.split("\n")[0])
    if n in want: print("=====PAGE",n); print(p.split("\n",1)[1][:mx])
