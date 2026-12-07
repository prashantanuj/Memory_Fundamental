import win32com.client as w, os, pymupdf
src = r"D:\AI Work\Result Review\Q2FY27 Banking Review_Sunidhi02122026.docx"
pdf = os.path.abspath("out.pdf")
wd = w.DispatchEx("Word.Application"); wd.Visible = False; wd.DisplayAlerts = 0
try:
    d = wd.Documents.Open(src, ReadOnly=True); d.ExportAsFixedFormat(pdf, 17); d.Close(False)
finally:
    wd.Quit()
doc = pymupdf.open(pdf); print("pages", len(doc))
for i, p in enumerate(doc): p.get_pixmap(dpi=70).save(f"pg{i+1}.png")
from PIL import Image
ims = [Image.open(f"pg{i+1}.png") for i in range(len(doc))]
W, H = ims[0].size
for k in range(0, len(ims), 4):
    sheet = Image.new("RGB", (W * 4, H), "white")
    for j, im in enumerate(ims[k:k + 4]): sheet.paste(im, (j * W, 0))
    sheet.save(f"sheet{k//4+1}.png")
