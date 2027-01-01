"""Replace the charts and the summary table in a 'Monthly NBFC Trend' deck with the latest ones from the workbook.

    python update_nbfc_deck.py "<deck>.pptx"
        updates the charts in that deck (a backup is saved first)
    python update_nbfc_deck.py "<new deck>.pptx" --from "<last month's deck>.pptx"
        copies last month's deck to the new name, then updates its charts

A deck name without a folder is looked for in '3 Monthly Reports\\Drafts and Unreleased'.
Every picture named like a chart of 'NBFC Credit by Sector.xlsx' (cht_...) is replaced, and 'tbl_summary'
is the table on the Summary tab. The commentary and title are NOT changed.
Run refresh_nbfc.py first. Close the deck and the workbook before running.
Needs Windows, Microsoft Excel and PowerPoint, and pywin32.
"""
import argparse
import os
import shutil
import sys
import tempfile

import win32com.client as w32

sys.dont_write_bytecode = True
from update_deck_charts import BOOKS, day, fail, find_chart, replace_picture, resolve, when_free

BOOK = 'NBFC Credit by Sector.xlsx'
TABLES = {'tbl_summary': ('Summary', 'A3:K19')}


def check_book(wb):
    rows = [r for r in wb.Worksheets('Checks').Range('CheckTable').Value2 if r[0]]
    bad = [r[0] for r in rows if r[3] not in ('OK', 'INFO', 'REVIEW')]
    review = [r[0] for r in rows if r[3] == 'REVIEW']
    control = wb.Worksheets('Control')
    if control.Range('B4').Value2 not in (None, ''):
        bad.append("the Control tab is set to an earlier month (clear the yellow 'Show reports up to' cell)")
    return day(control.Range('B5').Value2), int(wb.Worksheets('Charts').Range('B3').Value2), bad, review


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

    xl = pp = pres = wb = None
    notes = []
    done = 0
    try:
        xl = w32.DispatchEx('Excel.Application')
        xl.Visible = False
        xl.DisplayAlerts = False
        path = os.path.join(BOOKS, BOOK)
        wb = when_free(xl, lambda: xl.Workbooks.Open(path, UpdateLinks=0, ReadOnly=True))
        month, points, bad, review = check_book(wb)
        if bad:
            fail('the NBFC workbook is not ready:\n  ' + '\n  '.join(bad))
        notes.append(f'NBFC credit to {month:%b-%y}; time-series charts show {points} month(s)')
        notes += [f'please review (NBFC workbook): {r}' for r in review]

        pp = w32.Dispatch('PowerPoint.Application')
        for i in range(1, pp.Presentations.Count + 1):
            if os.path.normcase(pp.Presentations(i).FullName) == os.path.normcase(deck):
                fail('the deck is open in PowerPoint. Close it and run again.')
        if args.source:
            shutil.copyfile(source, deck)
            notes.append("new deck copied from last month's: title and commentary are still last month's")
        else:
            backup = os.path.join(tempfile.mkdtemp(prefix='nbfc_deck_'), 'backup of ' + os.path.basename(deck))
            shutil.copyfile(deck, backup)
            notes.append(f'backup of the deck before this run: {backup}')
        pres = pp.Presentations.Open(deck, False, False, True)
        if pres.ReadOnly:
            fail('the deck opened read-only; close it elsewhere and run again')

        wb.Activate()
        for n in range(1, pres.Slides.Count + 1):
            slide = pres.Slides(n)
            names = [slide.Shapes(i).Name for i in range(1, slide.Shapes.Count + 1)]
            for name in names:
                if name.startswith('cht_'):
                    ws = wb.Worksheets('Charts')
                    ws.Activate()  # Excel can only copy a chart reliably from the sheet in front
                    chart = find_chart(ws, name)
                    box = slide.Shapes(name)
                    # size the chart (in memory only) to the slide frame so labels are not stretched
                    scale = max(1.0, chart.Width / box.Width)
                    chart.Width, chart.Height = box.Width * scale, box.Height * scale
                    replace_picture(slide, name, lambda c=chart: c.Chart.CopyPicture(Appearance=1, Format=-4147))
                elif name in TABLES:
                    sheet, cells = TABLES[name]
                    ws = wb.Worksheets(sheet)
                    ws.Activate()
                    area = ws.Range(cells)
                    box = slide.Shapes(name)
                    box.LockAspectRatio = 0
                    box.Height = box.Width * area.Height / area.Width
                    replace_picture(slide, name, lambda a=area: a.CopyPicture(Appearance=1, Format=-4147))
                else:
                    continue
                done += 1
        if not done:
            fail('no chart pictures (named cht_... or tbl_summary) found in the deck')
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
        if wb is not None:
            try:
                wb.Close(False)
            except Exception as e:
                print('could not close the workbook:', e)
        if xl is not None:
            xl.Quit()

    print(f'Updated {done} charts and tables in {deck}')
    for n in notes:
        print(' -', n)


if __name__ == '__main__':
    sys.exit(main())
