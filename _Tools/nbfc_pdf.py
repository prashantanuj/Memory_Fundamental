"""Print the NBFCs tab of the valuation file to PDF (3 blocks per page).
usage: nbfc_pdf.py <scratch dir>"""
import datetime as dt, glob, os, shutil, sys
import win32com.client as w
from pypdf import PdfWriter

DIR = r"D:\AI Work\Valuation Update"
LIVE = DIR + r"\Banks and NBFC Valuation Estimates.xlsx"
OUT = DIR + rf"\NBFC Valuation Estimates {dt.date.today():%d-%b-%Y}.pdf"
SCRATCH = os.path.abspath(sys.argv[1])
os.makedirs(SCRATCH, exist_ok=True)
copy = os.path.join(SCRATCH, "print.xlsx")
shutil.copy2(LIVE, copy)

xl = w.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
parts = []
try:
    wb = xl.Workbooks.Open(copy, UpdateLinks=0)
    s = wb.Worksheets("NBFCs")
    starts = [c for c in range(13, 125) if s.Cells(3, c).Value]
    names = [s.Cells(3, c).Value for c in starts]
    assert len(starts) == 18 and all(b - a == 6 for a, b in zip(starts, starts[1:])), starts
    last_co = max(r for r in range(6, 50) if isinstance(s.Cells(r, 1).Value, float))
    # source line goes under the table on the last page; titles B2/M2 are cleared on the print copy
    source = s.Range("M2").Value
    note_row = next(r for r in range(last_co + 1, last_co + 8) if str(s.Cells(r, 2).Value or "").startswith("Notes:"))
    s.Range("B2").ClearContents()
    s.Range("M2").ClearContents()
    src_row = last_co + 1
    assert note_row > src_row and not s.Cells(src_row, 2).Value
    s.Cells(src_row, 2).Value = source
    notes = [src_row, note_row]
    for r, h in zip(notes, (90, 45)):
        text = s.Cells(r, 2).Value
        s.Range(s.Cells(r, 1), s.Cells(r, starts[-1] + 5)).UnMerge()
        s.Cells(r, 2).Value = text
        box = s.Range(s.Cells(r, 2), s.Cells(r, starts[-1] + 5))
        box.Merge()
        box.WrapText = True
        box.VerticalAlignment = -4160  # top
        s.Rows(r).RowHeight = h
    s.Cells(src_row, 2).Font.Size = 8
    s.Cells(src_row, 2).Font.Italic = True
    s.Columns("D:K").Hidden = True
    pages = [starts[i:i + 3] for i in range(0, len(starts), 3)]
    for n, blocks in enumerate(pages, 1):
        last = n == len(pages)
        s.Range(s.Columns(13), s.Columns(starts[-1] + 5)).Hidden = True
        for c in blocks:
            s.Range(s.Columns(c), s.Columns(c + 5)).Hidden = False
        ps = s.PageSetup
        ps.PrintTitleRows = ps.PrintTitleColumns = ""
        ps.PrintArea = s.Range(s.Cells(1, 1), s.Cells(notes[-1] if last else last_co, blocks[-1] + 5)).Address
        ps.Orientation, ps.PaperSize = 2, 9
        ps.Zoom = False
        ps.FitToPagesWide = ps.FitToPagesTall = 1
        ps.LeftMargin = ps.RightMargin = xl.InchesToPoints(0.3)
        ps.CenterHorizontally = False
        ps.LeftHeader = ps.CenterHeader = ps.RightHeader = ps.CenterFooter = ""
        ps.LeftFooter = "&8NBFCs: " + ", ".join(names[starts.index(c)] for c in blocks)
        ps.RightFooter = f"&8Page {n} of {len(pages)}"
        part = os.path.join(SCRATCH, f"p{n}.pdf")
        s.ExportAsFixedFormat(0, part)
        parts.append(part)
    wb.Close(False)
finally:
    xl.Quit()
m = PdfWriter()
for p in parts:
    m.append(p)
m.write(OUT)
m.close()
print(OUT, len(parts), "pages")
