import pymupdf, sys, glob, os, re


def page_rows(pg, tol=3.0):
    words = pg.get_text("words")  # x0,y0,x1,y1,word,block,line,wno
    words.sort(key=lambda w: ((w[1] + w[3]) / 2, w[0]))
    rows = []
    for w in words:
        yc = (w[1] + w[3]) / 2
        if rows and abs(rows[-1][0] - yc) <= tol:
            rows[-1][1].append(w)
            rows[-1][0] = (rows[-1][0] + yc) / 2
        else:
            rows.append([yc, [w]])
    out = []
    for yc, ws in rows:
        ws.sort(key=lambda w: w[0])
        line = ""
        lastx = None
        for w in ws:
            if lastx is not None and w[0] - lastx > 12:
                line += " | "
            elif lastx is not None:
                line += " "
            line += w[4]
            lastx = w[2]
        out.append(line)
    return out


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    f = sys.argv[1]
    pages = [int(x) for x in sys.argv[2].split(",")] if len(sys.argv) > 2 else None
    d = pymupdf.open(f)
    for i, pg in enumerate(d):
        if pages and (i + 1) not in pages:
            continue
        print(f"======== PAGE {i+1}")
        for l in page_rows(pg):
            print(l)


if __name__ == "__main__":
    main()
