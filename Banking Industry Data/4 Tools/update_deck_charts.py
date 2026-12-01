"""Replace the charts and MCLR tables in a 'Monthly Banking Trend' deck with the latest ones from the workbooks.

    python update_deck_charts.py "<deck>.pptx"
        updates the charts in that deck (a backup is saved first)
    python update_deck_charts.py "<new deck>.pptx" --from "<last month's deck>.pptx"
        copies last month's deck to the new name, then updates its charts

A deck name without a folder is looked for in '3 Monthly Reports\\Drafts and Unreleased'.
The commentary and title are NOT changed. Rate charts and MCLR tables come from 'Banks MCLR (new).xlsx';
refresh that workbook first. Close the deck and the workbooks before running.
Needs Windows, Microsoft Excel and PowerPoint, and pywin32.
"""
import argparse
import datetime as dt
import os
import re
import shutil
import sys
import tempfile
import time

import win32com.client as w32

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BOOKS = os.path.join(ROOT, '1 Master Workbooks')
DRAFTS = os.path.join(ROOT, '3 Monthly Reports', 'Drafts and Unreleased')
SCB = 'SCB Fortnightly data.xlsx'
SECTOR = 'Gross Bank Credit by Major Sectors.xlsx'
RATES = 'Banks MCLR (new).xlsx'

# (slide, picture name in the deck, workbook, sheet, chart: top-left cell or chart name)
CHARTS = [
    (3, 'Picture 1', 'scb', 'Charts', 'AO10'),
    (5, 'Picture 1', 'sec', 'Charts', 'AC10'), (5, 'Picture 2', 'sec', 'Charts', 'AC32'),
    (5, 'Picture 3', 'sec', 'Charts', 'AC54'), (5, 'Picture 4', 'sec', 'Charts', 'AD147'),
    (6, 'Picture 3', 'scb', 'Charts', 'AS36'),
    (6, 'Picture 8', 'rate', 'Charts', 'cht_td_os'), (6, 'Picture 12', 'rate', 'Charts', 'cht_td_fresh'),
    (7, 'Picture 4', 'rate', 'Charts', 'cht_walr_os'), (7, 'Picture 5', 'rate', 'Charts', 'cht_walr_fresh'),
    (7, 'Picture 7', 'rate', 'Charts', 'cht_mclr_psb'), (7, 'Picture 8', 'rate', 'Charts', 'cht_mclr_private'),
    (8, 'Picture 1', 'rate', 'Charts', 'cht_spread_psb'), (8, 'Picture 2', 'rate', 'Charts', 'cht_spread_private'),
]
TABLES = [(9, 'Picture 1', 'A3:Q15'), (9, 'Picture 2', 'A19:Q37')]  # MCLR tab of the rates workbook


def fail(msg):
    raise SystemExit('STOPPED: ' + msg)


def day(serial):
    return dt.date(1899, 12, 30) + dt.timedelta(days=int(serial))


def extend_fortnight(wb):
    """If a fortnight is later than the credit/deposit chart's last point, roll the chart forward to it.

    Done on a throw-away copy of the workbook, so nothing is saved in the master file.
    """
    main = wb.Worksheets('Gross Bank Credit & Deposits')
    sc = wb.Worksheets('Charts')
    col = main.Cells(21, main.Columns.Count).End(-4159).Column  # last fortnight heading
    head = main.Cells(21, col).Value
    if isinstance(head, str):
        hit = re.search(r'([A-Za-z]+)\.?\s*(\d{1,2})\s*,?\s*(\d{4})', head)
        if not hit:
            fail(f'cannot read the fortnight date "{head}" in {SCB}')
        month = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'].index(hit.group(1)[:3].lower()) + 1
        latest = dt.date(int(hit.group(3)), month, int(hit.group(2)))
    else:
        latest = dt.date(head.year, head.month, head.day)
    chart = find_chart(sc, 'AO10').Chart
    pattern = r'Charts!\$([A-Z]+)\$(\d+):\$([A-Z]+)\$\d+,\d+\)$'
    parts = [re.search(pattern, chart.SeriesCollection(k).Formula) for k in range(1, chart.SeriesCollection().Count + 1)]
    if not all(parts):
        fail('the credit/deposit chart ranges are not in the expected form')
    first = sc.Range(parts[0].group(1) + '4').Column
    last = sc.Range(parts[0].group(3) + '4').Column
    shown = day(sc.Cells(4, last).Value2)
    if latest <= shown:
        return f'credit/deposit chart ends {shown:%d-%b-%y} (no later fortnight)'
    new = last + 1
    if sc.Cells(4, new).Formula != '':
        fail('the column after the credit/deposit chart data is not empty')
    sc.Range(sc.Cells(4, last), sc.Cells(7, last)).Copy(sc.Range(sc.Cells(4, new), sc.Cells(7, new)))
    letter = main.Cells(1, col).Address.split('$')[1]
    this = sc.Cells(1, new).Address.split('$')[1]
    sc.Cells(4, new).Formula = str((latest - dt.date(1899, 12, 30)).days)
    sc.Cells(5, new).Formula = f"='Gross Bank Credit & Deposits'!{letter}24/1000"
    sc.Cells(6, new).Formula = f"='Gross Bank Credit & Deposits'!{letter}26/1000"
    sc.Cells(7, new).Formula = f'=+{this}5/{this}6'
    for k, part in enumerate(parts, 1):
        row = int(part.group(2))
        series = chart.SeriesCollection(k)
        series.Values = sc.Range(sc.Cells(row, first + 1), sc.Cells(row, new))
        series.XValues = sc.Range(sc.Cells(4, first + 1), sc.Cells(4, new))
    wb.Application.Calculate()
    return f'credit/deposit chart rolled forward to the {latest:%d-%b-%y} fortnight (master file unchanged)'


def find_chart(ws, key):
    objs = [ws.ChartObjects(i) for i in range(1, ws.ChartObjects().Count + 1)]
    if key.startswith('cht_'):
        found = [o for o in objs if o.Name == key]
    else:
        cell = ws.Range(key)
        found = [o for o in objs if o.TopLeftCell.Row == cell.Row and o.TopLeftCell.Column == cell.Column]
    if len(found) != 1:
        fail(f'expected one chart "{key}" on sheet {ws.Name} of {ws.Parent.Name}, found {len(found)}')
    return found[0]


def replace_picture(slide, name, copier):
    old = slide.Shapes(name)
    box = (old.Left, old.Top, old.Width, old.Height)
    order = old.ZOrderPosition
    for attempt in range(6):  # the clipboard is sometimes not ready
        try:
            copier()
            time.sleep(0.6)
            new = slide.Shapes.PasteSpecial(DataType=2).Item(1)  # enhanced metafile
            break
        except Exception:
            if attempt == 5:
                print(f'failed on picture "{name}" of slide {slide.SlideIndex}')
                raise
            time.sleep(1.5)
    new.LockAspectRatio = 0
    new.Left, new.Top, new.Width, new.Height = box
    old.Delete()
    new.Name = name
    while new.ZOrderPosition > order:
        new.ZOrder(3)  # send backward


def check_rates(wb):
    bad = [row[0] for row in wb.Worksheets('Checks').Range('CheckTable').Value2 if row[0] and row[3] != 'OK']
    control = wb.Worksheets('Control')
    if control.Range('B5').Value2 not in (None, ''):
        bad.append("the Control tab is set to an earlier month (clear the yellow 'Show reports up to' cell)")
    return (day(control.Range('B6').Value2), day(control.Range('B7').Value2)), bad


def resolve(name):
    return os.path.abspath(name) if os.path.dirname(name) else os.path.join(DRAFTS, name)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('deck')
    ap.add_argument('--from', dest='source', help="last month's deck, to start a new one")
    ap.add_argument('--preview', help='folder to save a picture of every slide')
    args = ap.parse_args()
    deck = resolve(args.deck)
    if args.source:
        if os.path.exists(deck):
            fail(f'{deck} already exists; run without --from to update its charts')
        source = resolve(args.source)
        if not os.path.isfile(source):
            fail(f'not found: {source}')
    elif not os.path.isfile(deck):
        fail(f'not found: {deck}')

    work = tempfile.mkdtemp(prefix='banking_deck_')
    xl = pp = pres = None
    books = {}
    notes = []
    try:
        xl = w32.DispatchEx('Excel.Application')
        xl.Visible = False
        xl.DisplayAlerts = False
        scb_copy = os.path.join(work, SCB)
        shutil.copyfile(os.path.join(BOOKS, SCB), scb_copy)
        books['scb'] = xl.Workbooks.Open(scb_copy, UpdateLinks=0)
        for key, name in (('sec', SECTOR), ('rate', RATES)):
            books[key] = xl.Workbooks.Open(os.path.join(BOOKS, name), UpdateLinks=0, ReadOnly=True)
        (rate_month, mclr_month), bad = check_rates(books['rate'])
        if bad:
            fail('the rates workbook is not ready:\n  ' + '\n  '.join(bad))
        notes.append(f'rates workbook: lending and deposit rates to {rate_month:%b-%y}, MCLR to {mclr_month:%b-%y}')
        notes.append(extend_fortnight(books['scb']))

        pp = w32.Dispatch('PowerPoint.Application')
        for i in range(1, pp.Presentations.Count + 1):
            if os.path.normcase(pp.Presentations(i).FullName) == os.path.normcase(deck):
                fail('the deck is open in PowerPoint. Close it and run again.')
        if args.source:
            shutil.copyfile(source, deck)
            notes.append("new deck copied from last month's: title and commentary are still last month's")
        else:
            backup = os.path.join(work, 'backup of ' + os.path.basename(deck))
            shutil.copyfile(deck, backup)
            notes.append(f'backup of the deck before this run: {backup}')
        pres = pp.Presentations.Open(deck, False, False, True)
        if pres.ReadOnly:
            fail('the deck opened read-only; close it elsewhere and run again')

        for slide_no, picture, book, sheet, key in CHARTS:
            ws = books[book].Worksheets(sheet)
            books[book].Activate()
            ws.Activate()  # Excel can only copy a chart reliably from the sheet in front
            chart = find_chart(ws, key)
            box = pres.Slides(slide_no).Shapes(picture)
            # size the chart (in memory only) to the slide frame so labels are not stretched
            scale = max(1.0, chart.Width / box.Width, chart.Height / box.Height if slide_no == 6 else 1.0)
            chart.Width, chart.Height = box.Width * scale, box.Height * scale
            replace_picture(pres.Slides(slide_no), picture,
                            lambda c=chart: c.Chart.CopyPicture(Appearance=1, Format=-4147))
        table = books['rate'].Worksheets('MCLR')
        books['rate'].Activate()
        table.Activate()
        for slide_no, picture, cells in TABLES:
            replace_picture(pres.Slides(slide_no), picture,
                            lambda a=cells: table.Range(a).CopyPicture(Appearance=1, Format=-4147))
        pres.Save()
        if args.preview:
            os.makedirs(args.preview, exist_ok=True)
            for i in range(1, pres.Slides.Count + 1):
                pres.Slides(i).Export(os.path.join(os.path.abspath(args.preview), f'slide{i:02d}.png'), 'PNG', 1500, 1125)
    finally:
        if pres is not None:
            pres.Close()
        if pp is not None and pp.Presentations.Count == 0:
            pp.Quit()
        for b in books.values():
            try:
                b.Close(False)
            except Exception as e:
                print('could not close a workbook:', e)
        if xl is not None:
            xl.Quit()

    print(f'Updated {len(CHARTS)} charts and {len(TABLES)} tables in {deck}')
    for n in notes:
        print(' -', n)


if __name__ == '__main__':
    sys.exit(main())
