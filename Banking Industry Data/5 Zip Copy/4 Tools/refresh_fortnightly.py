"""Monthly / fortnightly refresh of 'SCB Fortnightly data (new).xlsx' from RBI's
'Scheduled Banks' Statement of Position in India'.

How to use
    1. Save RBI's statement (PDF, any file name) in '2 RBI Source Data\\Inbox'.
    2. Close the workbook in Excel.
    3. Run:  python refresh_fortnightly.py
       (or give a file:  python refresh_fortnightly.py "C:\\path\\to\\statement.pdf")
    Without a new file it simply rebuilds the data from the statements already saved.

Every run reads all statements in '2 RBI Source Data\\Fortnightly Statements' again. For each date the
figure from the latest release is used. Figures typed in the old workbook (D_Seed tab) fill the
fortnights for which no statement is saved. Figures are Rs billion (RBI's Rs crore / 100).
Scheduled commercial banks only. Needs Windows, Microsoft Excel, PyMuPDF, openpyxl and pywin32.
"""
import argparse
import datetime as dt
import glob
import os
import re
import shutil
import sys
import time

import openpyxl
import pymupdf

sys.dont_write_bytecode = True
from refresh_rates import INBOX, MONTHS, ROOT, fail, label, serial

WORKBOOK = os.path.join(ROOT, '1 Master Workbooks', 'SCB Fortnightly data (new).xlsx')
SOURCES = os.path.join(ROOT, '2 RBI Source Data', 'Fortnightly Statements')
SEED_NAME = 'old workbook (typed)'
ROLES = ('year-ago', 'previous', 'current')


def to_date(text):
    """'27-AUG-2021', '18-Jun-21' or '2026-05-15 ...' -> date."""
    if isinstance(text, dt.datetime):
        return text.date()
    if isinstance(text, dt.date):
        return text
    hit = re.search(r'(\d{4})-(\d\d)-(\d\d)', str(text))
    if hit:
        return dt.date(*map(int, hit.groups()))
    hit = re.search(r'(\d{1,2})\s*-\s*([A-Za-z]{3,4})\s*-\s*(\d{2,4})', str(text))
    if not hit:
        raise ValueError(f'not a date: {text!r}')
    year = int(hit.group(3))
    year += 2000 if year < 100 else 0
    return dt.date(year, MONTHS.index(hit.group(2)[:3].lower()) + 1, int(hit.group(1)))


def observations(asof, dates, dep, cred, source, rank):
    """One row per date the statement reports; dep and cred are in Rs crore."""
    out = []
    for role, day, d, c in zip(ROLES, dates, dep, cred):
        if day is None:
            continue
        out.append(dict(date=day, release=asof, role=role, dep=d / 100, cred=c / 100,
                        compare=dates[0] if role == 'current' else None, source=source, rank=rank))
    return out


def read_pdf(path):
    doc = pymupdf.open(path)
    lines = []  # (page, height, words from left to right)
    for number_, page in enumerate(doc):
        words = sorted(page.get_text('words'), key=lambda w: ((w[1] + w[3]) / 2, w[0]))
        current, height = [], None
        for w in words:
            middle = (w[1] + w[3]) / 2
            if height is None or middle - height <= 3:
                current.append(w)
                height = middle if height is None else height
            else:
                lines.append((number_, height, sorted(current, key=lambda x: x[0])))
                current, height = [w], middle
        if current:
            lines.append((number_, height, sorted(current, key=lambda x: x[0])))
    joined = [' '.join(w[4] for w in line[2]) for line in lines]
    dates = None
    for text in joined:
        found = re.findall(r'\d{1,2}\s*-\s*[A-Za-z]{3,4}\s*-\s*\d{2,4}', text)
        if len(found) >= 6:
            dates = [to_date(x) for x in found[:3]]
            break
    head = re.search(r'as\s+on\s+(?:\w+day\s*,\s*)?([A-Za-z]+)\s+(\d{1,2})\s*,\s*(\d{4})', ' '.join(joined))
    if not head or not dates:
        raise ValueError('statement date or column dates not found')
    asof = dt.date(int(head.group(3)), MONTHS.index(head.group(1)[:3].lower()) + 1, int(head.group(2)))
    if dates[2] != asof:
        raise ValueError(f'heading says {asof} but the third column is {dates[2]}')

    def row(pattern):
        """The six figures on the row with this label; they may sit a few points above or below it."""
        for (number_, height, _), text in zip(lines, joined):
            if re.search(pattern, text, re.I):
                break
        else:
            raise ValueError('row not found: ' + pattern)
        near = []
        for w in doc[number_].get_text('words'):
            hit = re.match(r'^(\d{3,}(?:\.\d+)?)[#*$£@^]*$', w[4])  # figures in brackets are skipped
            gap = (w[1] + w[3]) / 2 - height
            if hit and -9 <= gap <= 13:
                near.append((abs(gap), (w[0] + w[2]) / 2, float(hit.group(1))))
        picked = []
        for _, x, value in sorted(near):
            if all(abs(x - other) > 25 for other, _v in picked):
                picked.append((x, value))
        if len(picked) != 6:
            raise ValueError(f'{len(picked)} figures instead of 6 on row {pattern}')
        return [value for _, value in sorted(picked)]

    dep, demand, term = row(r'Deposits \(other than'), row(r'^i\)\s*Demand'), row(r'^ii\)\s*Time')
    cred = row(r'CREDIT \(Excluding')
    parts = [row(p) for p in (r'a\)\s*Loans,', r'b\)\s*Inland', r'c\)\s*Inland', r'd\)\s*Foreign', r'e\)\s*Foreign')]
    if max(abs(a + b - c) for a, b, c in zip(demand, term, dep)) > 1:
        raise ValueError('demand and time deposits do not add to total deposits')
    if max(abs(sum(p[k] for p in parts) - cred[k]) for k in range(6)) > 1:
        raise ValueError('loans and bills do not add to bank credit')
    # the first three columns are scheduled commercial banks
    return observations(asof, dates, dep[:3], cred[:3], os.path.basename(path), 3)


def read_web_copy(path):
    """Excel copies of the figures shown on RBI's web page (two layouts)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    wb.close()
    name = os.path.basename(path)
    heads = [str(r[0]).strip() if r and r[0] is not None else '' for r in rows]
    out = []
    if 'As on' in heads:  # one line per statement: date, year-ago date, deposits x2, credit x2
        for r in rows[heads.index('As on') + 1:]:
            try:
                asof, ago = to_date(r[0]), to_date(r[1])
            except (ValueError, IndexError):
                continue
            out += observations(asof, [ago, None, asof], [float(r[2]), 0, float(r[3])],
                                [float(r[4]), 0, float(r[5])], name, 1)
    elif 'Item' in heads:  # full statement: year-ago, previous and current columns
        dates = [to_date(x) for x in rows[heads.index('Item')][1:4]]

        def row(start):
            return [float(x) for x in next(r for r, h in zip(rows, heads) if h.startswith(start))[1:4]]

        dep, cred = row('Deposits (other than'), row('Bank credit (excluding')
        parts = [row(s) for s in ('Loans, cash', 'Inland bills purchased', 'Inland bills discounted',
                                  'Foreign bills purchased', 'Foreign bills discounted')]
        if max(abs(sum(p[k] for p in parts) - cred[k]) for k in range(3)) > 1:
            raise ValueError('loans and bills do not add to bank credit')
        out = observations(dates[2], dates, dep, cred, name, 2)
    if not out:
        raise ValueError('no statement figures found')
    return out


def read_statement(path):
    try:
        return read_pdf(path) if path.lower().endswith('.pdf') else read_web_copy(path)
    except Exception as e:
        fail(f'cannot read {os.path.basename(path)}: {e}')


def all_sources():
    files = sorted(glob.glob(os.path.join(SOURCES, '*.pdf')) + glob.glob(os.path.join(SOURCES, '*.xlsx')))
    return [f for f in files if not os.path.basename(f).startswith('~')]


def merge(sourced, seed):
    """One row per (date, release).

    A figure typed in the old workbook is used only if no saved statement shows it: either the date is in
    no statement, or the typed figure differs from all of them (taken to be a revision from a statement
    that is not saved). It then ranks just after the date's own statement, so later releases replace it.
    """
    rows = {}
    for r in sorted(sourced, key=lambda r: r['rank']):
        key = (r['date'], r['release'])
        if key in rows and r['compare'] is None:
            r = dict(r, compare=rows[key]['compare'])
        rows[key] = r
    by_date = {}
    for key in sorted(rows):
        by_date.setdefault(key[0], []).append(rows[key])
    for day, dep, cred, compare in seed:
        found = by_date.get(day, [])
        if any(r['compare'] for r in found):
            compare = None  # the statement's own comparison date takes precedence
        if any(abs(r['dep'] - dep) < 0.5 and abs(r['cred'] - cred) < 0.5 for r in found):
            if compare:  # keep only the comparison date, on the latest statement row
                found[-1]['compare'] = compare
            continue
        release = day + dt.timedelta(days=1)
        rows[(day, release)] = dict(date=day, release=release, role='typed', dep=dep, cred=cred,
                                    compare=compare, source=SEED_NAME, rank=0)
    return [rows[k] for k in sorted(rows)]


def read_seed(ws):
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    if last < 4:
        return []
    out = []
    base = dt.date(1899, 12, 30)
    for day, dep, cred, compare in ws.Range(ws.Cells(4, 1), ws.Cells(last, 4)).Value2:
        out.append((base + dt.timedelta(days=int(day)), dep, cred,
                    base + dt.timedelta(days=int(compare)) if compare else None))
    return out


def series(wb):
    """{date serial: (deposits, credit)} as the workbook currently calculates it."""
    values = wb.Worksheets('Fortnightly').Range('SeriesTable').Value2
    return {r[0]: (r[2], r[3]) for r in values if isinstance(r[0], float)}


def wait(xl):
    """Let Excel finish calculating; it refuses calls while busy."""
    for _ in range(120):
        try:
            if xl.CalculationState == 0:
                return
        except Exception:
            pass
        time.sleep(1)


def fill(wb, sourced, source_note):
    xl = wb.Application
    before = series(wb)
    rows = merge(sourced, read_seed(wb.Worksheets('D_Seed')))
    ws = wb.Worksheets('D_Obs')
    ws.Range('A4:G2000').ClearContents()
    block = tuple((serial(r['date']), serial(r['release']), r['role'], r['dep'], r['cred'],
                   serial(r['compare']) if r['compare'] else None, r['source']) for r in rows)
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + len(block), 7)).Value2 = block
    wb.Worksheets('Control').Range('SourceNote').Value = source_note
    wb.Worksheets('Control').Range('RefreshedOn').Value2 = serial(dt.date.today())
    xl.CalculateFull()
    wait(xl)
    after = series(wb)
    changes = []
    for day, old in before.items():
        new = after.get(day)
        for k, item in enumerate(('Deposits', 'Bank credit')):
            if not isinstance(old[k], float) or old[k] == 0:
                continue
            value = new[k] if new else None
            if value is None or abs(value - old[k]) > 0.05:
                changes.append((day, item, old[k], value if value is not None else 'removed'))
    log = wb.Worksheets('Change Log')
    log.Range('A4:E2000').ClearContents()
    log.Range('A2').Value = f'Last refresh {dt.datetime.now():%d-%b-%Y %H:%M}: {len(changes)} earlier figures changed (Rs billion).'
    if changes:
        block = tuple((d, i, o, n, n - o if isinstance(n, float) else None) for d, i, o, n in sorted(changes))
        log.Range(log.Cells(4, 1), log.Cells(3 + len(block), 5)).Value2 = block
    return rows, changes


def summary(wb):
    values = wb.Worksheets('Checks').Range('CheckTable').Value2
    return [tuple(r[:4]) for r in values if r[0]]


def show(x):
    if isinstance(x, float) and x > 30000:
        return f'{dt.date(1899, 12, 30) + dt.timedelta(days=int(x)):%d-%b-%y}'
    return label(x)


def update_workbook(sourced, note, workbook):
    import win32com.client as w32
    xl = w32.DispatchEx('Excel.Application')
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(os.path.abspath(workbook), UpdateLinks=0)
        if wb.ReadOnly:
            fail('the workbook is open elsewhere. Close it in Excel and run again.')
        rows, changes = fill(wb, sourced, note)
        checks = summary(wb)
        wb.Worksheets('Control').Activate()
        wb.Save()
        return rows, changes, checks
    finally:
        xl.Quit()  # alerts are off, so anything unsaved is discarded


def file_copy(path, observations_):
    asof = max(r['release'] for r in observations_)
    stem = f'{asof:%Y-%m-%d} SCB Statement' + ('' if path.lower().endswith('.pdf') else ' (RBI website copy)')
    ext = os.path.splitext(path)[1].lower()
    target, n = os.path.join(SOURCES, stem + ext), 1
    while os.path.exists(target):
        if open(target, 'rb').read() == open(path, 'rb').read():
            return target
        n += 1
        target = os.path.join(SOURCES, f'{stem} (version {n}){ext}')
    shutil.copyfile(path, target)
    return target


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('statements', nargs='*', help='new statement files; default: those in the Inbox folder')
    ap.add_argument('--workbook', default=WORKBOOK)
    args = ap.parse_args()

    new = [os.path.abspath(p) for p in args.statements]
    inbox = []
    if not new and os.path.isdir(INBOX):
        for f in sorted(os.listdir(INBOX)):
            path = os.path.join(INBOX, f)
            if f.lower().endswith('.pdf'):
                inbox.append(path)
            elif f.lower().endswith('.xlsx') and not f.startswith('~'):
                wb = openpyxl.load_workbook(path, read_only=True)
                # the rates, sectoral and NBFC downloads have their own scripts
                other = any('mclr' in n.lower() or re.match(r'^\s*statement\s*(1|2|i|ii)\s*$', n, re.I) for n in wb.sheetnames)
                wb.close()
                from refresh_nbfc import is_nbfc
                if not other and not is_nbfc(path):
                    inbox.append(path)
        new = inbox
    for p in new:
        if not os.path.isfile(p):
            fail(f'file not found: {p}')
    parsed = {p: read_statement(p) for p in new}  # read all new files before filing any of them
    filed = [file_copy(p, obs) for p, obs in parsed.items()]

    sourced = []
    for path in all_sources():
        sourced += read_statement(path)
    latest = max(r['date'] for r in sourced)
    note = f'{len(all_sources())} statement files, latest fortnight {latest:%d-%b-%Y}'
    import pywintypes
    for attempt in (1, 2, 3):
        try:
            rows, changes, checks = update_workbook(sourced, note, args.workbook)
            break
        except (pywintypes.com_error, AttributeError):  # Excel busy: nothing saved, start again
            if attempt == 3:
                raise
            time.sleep(10)
    for p in inbox:
        os.remove(p)  # the filed copy now holds it

    print(f'Refreshed from {note}.')
    for p in filed:
        print(' added:', os.path.basename(p))
    print(f'Earlier figures changed: {len(changes)} (see the Change Log tab).')
    for item, found, expected, status in checks:
        print(f'  {status:6} {item}: {show(found)}' + (f' (expected {show(expected)})' if expected not in (None, '') else ''))


if __name__ == '__main__':
    sys.exit(main())
