import win32com.client as w, os, json, pymupdf
from PIL import Image
S = os.path.dirname(os.path.abspath(__file__))
OUT = 'D:/AI Work/Misc Research Work/Sector Studies/Private Bank NIM and Treasury Analysis/Thematic Report/'
NAME = 'Private Banks NIM and Treasury_Thematic Report_Sunidhi10122026'
x = w.DispatchEx('Word.Application'); x.Visible = False; x.DisplayAlerts = 0
try:
    d = x.Documents.Open(os.path.abspath(OUT + NAME + '.docx'), False, True)
    d.ExportAsFixedFormat(os.path.abspath(OUT + NAME + '.pdf'), 17)
    d.Close(False)
finally:
    x.Quit()
pdf = pymupdf.open(OUT + NAME + '.pdf')
TOC = ['The investment theme', 'The rate cycle and how it reaches banks', 'Balance sheet: credit, deposits and liquidity', 'Net interest margin: where private banks stand', 'What the rate hikes do to margins',
       'Treasury income and the bond book', 'Earnings, asset quality and capital', 'Valuation and view', 'Workings and assumptions', 'Bank-wise financial summary', 'Disclosures and disclaimer']
pages = {}
for t in TOC:
    for i in range(2, len(pdf)):
        if any(l.strip().lower() == t.lower() for l in pdf[i].get_text().split('\n')):
            pages[t] = i + 1
            break
json.dump(pages, open(S + '/pages.json', 'w'))
print('pages', len(pdf), pages)
ims = []
for p in pdf:
    m = p.get_pixmap(dpi=45)
    ims.append(Image.frombytes('RGB', (m.width, m.height), m.samples))
wd, ht = ims[0].size
for n in range(0, len(ims), 10):
    g = Image.new('RGB', (wd * 5, ht * 2), '#888888')
    for k, im in enumerate(ims[n:n + 10]):
        g.paste(im, ((k % 5) * wd + 0, (k // 5) * ht))
    g.save(S + f'/rep{n // 10}.png')
