# Minimal mate-in-2 solver (no castling / en passant needed here)
F="abcdefgh"
def sq(s): return (F.index(s[0]), int(s[1])-1)
def nm(p): return F[p[0]]+str(p[1]+1)
D={'R':[(1,0),(-1,0),(0,1),(0,-1)],'B':[(1,1),(1,-1),(-1,1),(-1,-1)]}
D['Q']=D['K']=D['R']+D['B']
N=[(1,2),(2,1),(-1,2),(-2,1),(1,-2),(2,-1),(-1,-2),(-2,-1)]
on=lambda x,y:0<=x<8 and 0<=y<8
def moves(b,w):
    for p,pc in list(b.items()):
        if pc.isupper()!=w: continue
        t=pc.upper(); x,y=p
        if t=='P':
            d=1 if w else -1
            if on(x,y+d) and (x,y+d) not in b:
                yield p,(x,y+d)
                if y==(1 if w else 6) and (x,y+2*d) not in b: yield p,(x,y+2*d)
            for dx in (-1,1):
                q=(x+dx,y+d)
                if q in b and b[q].isupper()!=w: yield p,q
            continue
        for dx,dy in (N if t=='N' else D[t]):
            i,j=x+dx,y+dy
            while on(i,j):
                q=(i,j)
                if q in b and b[q].isupper()==w: break
                yield p,q
                if q in b or t in 'NK': break
                i+=dx; j+=dy
def check(b,w):
    k=next(p for p,c in b.items() if c==('K' if w else 'k'))
    return any(q==k for _,q in moves(b,not w))
def legal(b,w):
    for p,q in moves(b,w):
        c=dict(b); c[q]=c.pop(p)
        if c[q].upper()=='P' and q[1] in (0,7): c[q]='Q' if w else 'q'
        if not check(c,w): yield (p,q),c
def mate(b,w): return check(b,w) and next(legal(b,w),None) is None
def san(b,m):
    p,q=m; t=b[p].upper(); x='x' if q in b else ''
    if t=='P': return (F[p[0]]+'x' if x else '')+nm(q)
    return t+nm(p)+x+nm(q)
def mates(b): return [(m,c) for m,c in legal(b,True) if mate(c,False)]
def solve(b):
    out=[]
    for m,c in legal(b,True):
        replies=list(legal(c,False))
        if not replies: continue
        lines=[]
        for r,d in replies:
            mm=mates(d)
            if not mm: break
            lines.append((san(c,r),[san(d,x) for x,_ in mm]))
        else: out.append((san(b,m),check(c,False),lines))
    return out
