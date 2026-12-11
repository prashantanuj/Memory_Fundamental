"""Page-image contact sheets of a PDF or Word file for checking. usage: render.py <file> <out dir> <prefix>"""
import os, sys
import pymupdf

src, out, pre = sys.argv[1], os.path.abspath(sys.argv[2]), sys.argv[3]
os.makedirs(out, exist_ok=True)
if src.endswith(".docx"):
    import win32com.client as w
    pdf = os.path.join(out, pre + ".pdf")
    app = w.DispatchEx("Word.Application")
    app.Visible = False
    try:
        d = app.Documents.Open(os.path.abspath(src), ReadOnly=True)
        d.ExportAsFixedFormat(pdf, 17)
        d.Close(False)
    finally:
        app.Quit()
    src = pdf
pm = [p.get_pixmap(dpi=50) for p in pymupdf.open(src)]
W, H = pm[0].width, pm[0].height
for s in range(0, len(pm), 8):
    sh = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, W * 4, H * 2), False)
    sh.clear_with(120)
    for i, t in enumerate(pm[s:s + 8]):
        t.set_origin((i % 4) * W, (i // 4) * H)
        sh.copy(t, t.irect)
    sh.save(os.path.join(out, f"{pre}{s//8+1}.png"))
print(len(pm), "pages")
