"""Render the report to page images for checking. usage: render.py <scratch dir>"""
import sys, os
import win32com.client as w
import pymupdf

out = os.path.abspath(sys.argv[1])
pdf = os.path.join(out, "report.pdf")
app = w.DispatchEx("Word.Application")
app.Visible = False
try:
    d = app.Documents.Open(r"D:\AI Work\Quant Analysis\Banks\Bank Quant Analysis - Detailed Report.docx", ReadOnly=True)
    d.ExportAsFixedFormat(pdf, 17)
    d.Close(False)
finally:
    app.Quit()
pages = pymupdf.open(pdf)
cols = 4
tiles = [p.get_pixmap(dpi=50) for p in pages]
W, Ht = tiles[0].width, tiles[0].height
for s in range(0, len(tiles), 8):
    sheet = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, W * cols, Ht * 2), False)
    sheet.clear_with(120)
    for i, t in enumerate(tiles[s:s + 8]):
        t.set_origin((i % cols) * W, (i // cols) * Ht)
        sheet.copy(t, t.irect)
    sheet.save(os.path.join(out, f"sheet{s//8+1}.png"))
print(len(tiles), "pages")
