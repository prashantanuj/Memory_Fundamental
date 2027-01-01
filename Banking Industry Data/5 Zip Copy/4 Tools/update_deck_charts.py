"""Replace the charts and MCLR tables in a 'Monthly Banking Trend' deck with the latest ones from the workbooks.

    python update_deck_charts.py "<deck>.pptx"
        updates the charts in that deck (a backup is saved first)
    python update_deck_charts.py "<new deck>.pptx" --from "<last month's deck>.pptx"
        copies last month's deck to the new name, then updates its charts

A deck name without a folder is looked for in '3 Monthly Reports\\Drafts and Unreleased'.
The commentary and title are NOT changed. Credit and deposit charts come from 'SCB Fortnightly data (new).xlsx',
rate charts and MCLR tables from 'Banks MCLR (new).xlsx', sector charts from
'Gross Bank Credit by Major Sectors (new).xlsx'.
Refresh those first. Close the deck and the workbooks before running.
Needs Windows, Microsoft Excel and PowerPoint, and pywin32.
"""
import argparse
import datetime as dt
import os
import shutil
import sys
import tempfile
import time

import pywintypes
import win32com.client as w32

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BOOKS = os.path.join(ROOT, '1 Master Workbooks')
DRAFTS = os.path.join(ROOT, '3 Monthly Reports', 'Drafts and Unreleased')
SCB = 'SCB Fortnightly data (new).xlsx'
SECTOR = 'Gross Bank Credit by Major Sectors (new).xlsx'
RATES = 'Banks MCLR (new).xlsx'

# (slide, picture name in the deck, workbook, sheet, chart name)
CHARTS = [
    (3, 'Picture 1', 'scb', 'Charts', 'cht_cd_ratio'),
    (5, 'Picture 1', 'sec', 'Charts', 'cht_gbc'), (5, 'Picture 2', 'sec', 'Charts', 'cht_ind'),
    (5, 'Picture 3', 'sec', 'Charts', 'cht_serv'), (5, 'Picture 4', 'sec', 'Charts', 'cht_pl'),
    (6, 'Picture 3', 'scb', 'Charts', 'cht_deposit_growth'),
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


def when_free(xl, call):
    """Run an Excel call, waiting while Excel is busy opening or calculating (it rejects calls then)."""
    for attempt in range(120):
        try:
            result = call()
            if xl.CalculationState == 0:
                return result
            while xl.CalculationState != 0:
                time.sleep(1)
            return result
        except (pywintypes.com_error, AttributeError) as e:
            busy = isinstance(e, AttributeError) or e.hresult == -2147418111
            if not busy or attempt == 119:
                raise
            time.sleep(1)


def find_chart(ws, key):
    objs = [ws.ChartObjects(i) for i in range(1, ws.ChartObjects().Count + 1)]
    found = [o for o in objs if o.Name == key]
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


def check_fortnightly(wb):
    """Latest fortnight and month-end shown, problems that stop the run, and points to review."""
    rows = [r for r in wb.Worksheets('Checks').Range('CheckTable').Value2 if r[0]]
    bad = [r[0] for r in rows if r[3] not in ('OK', 'INFO', 'REVIEW')]
    review = [r[0] for r in rows if r[3] == 'REVIEW']
    control = wb.Worksheets('Control')
    if control.Range('B4').Value2 not in (None, ''):
        bad.append("the Control tab is set to an earlier date (clear the yellow 'Show reports up to' cell)")
    return (day(control.Range('B5').Value2), day(control.Range('B6').Value2)), bad, review


def check_sector(wb):
    """Report month shown and any problems that stop the run."""
    bad = [r[0] for r in wb.Worksheets('Checks').Range('CheckTable').Value2 if r[0] and r[3] not in ('OK', 'INFO')]
    control = wb.Worksheets('Control')
    if control.Range('B5').Value2 not in (None, ''):
        bad.append("the Control tab is set to an earlier month (clear the yellow 'Show reports up to' cell)")
    return day(control.Range('B6').Value2), bad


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
        for key, name in (('scb', SCB), ('sec', SECTOR), ('rate', RATES)):
            path = os.path.join(BOOKS, name)
            books[key] = when_free(xl, lambda: xl.Workbooks.Open(path, UpdateLinks=0, ReadOnly=True))
        (rate_month, mclr_month), bad = check_rates(books['rate'])
        if bad:
            fail('the rates workbook is not ready:\n  ' + '\n  '.join(bad))
        notes.append(f'rates workbook: lending and deposit rates to {rate_month:%b-%y}, MCLR to {mclr_month:%b-%y}')
        (fortnight, month_end), bad, review = check_fortnightly(books['scb'])
        if bad:
            fail('the fortnightly workbook is not ready:\n  ' + '\n  '.join(bad))
        notes.append(f'fortnightly workbook: latest fortnight {fortnight:%d-%b-%y}, latest month-end {month_end:%d-%b-%y}')
        notes += [f'please review (fortnightly workbook): {r}' for r in review]
        if fortnight == month_end:
            notes.append("the latest point is a month-end: remove the 'Fortnightly' callout on slide 3")
        else:
            notes.append("the last bar on slide 3 is a mid-month fortnight: keep the 'Fortnightly' callout on it")

        sector_month, bad = check_sector(books['sec'])
        if bad:
            fail('the sectoral workbook is not ready:\n  ' + '\n  '.join(bad))
        notes.append(f'sectoral workbook: sector credit to {sector_month:%b-%y}')
        if (sector_month.year, sector_month.month) != (rate_month.year, rate_month.month):
            notes.append(f'please review: sector credit is for {sector_month:%b-%y} but lending rates are for {rate_month:%b-%y}')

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
