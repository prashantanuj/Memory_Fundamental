import pymupdf,sys
f,p,out=sys.argv[1],int(sys.argv[2]),sys.argv[3]
d=pymupdf.open(f); pg=d[p-1]
pg.get_pixmap(dpi=int(sys.argv[4]) if len(sys.argv)>4 else 90).save(out)
