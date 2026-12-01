"""Monthly refresh of 'Banks MCLR (new).xlsx' from RBI's 'Lending and Deposit Rates' Excel file.

How to use
    1. Save RBI's download (any file name) in '2 RBI Source Data\\Inbox'.
    2. Close the workbook in Excel.
    3. Run:  python refresh_rates.py
       (or give a file:  python refresh_rates.py "C:\\path\\to\\file.xlsx")

The RBI file carries the full history, so every data tab is rewritten from it. Values that RBI
has changed since the last refresh are listed on the 'Change Log' tab.
Needs Windows, Microsoft Excel, openpyxl and pywin32.
"""
import argparse
import calendar
import datetime as dt
import math
import os
import re
import shutil
import sys
import time

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
WORKBOOK = os.path.join(ROOT, '1 Master Workbooks', 'Banks MCLR (new).xlsx')
SOURCES = os.path.join(ROOT, '2 RBI Source Data', 'Lending and Deposit Rates')
INBOX = os.path.join(ROOT, '2 RBI Source Data', 'Inbox')

GROUPS = ['PSB', 'Private', 'Foreign', 'SCB']
GROUP_HEADS = ['public sector banks', 'private sector banks', 'foreign banks', 'scheduled commercial banks']

# data tab -> (title, words that identify the RBI sheet, kind)
TABLES = {
    'D_WALR_OS': ('Lending rate on outstanding rupee loans (WALR, %)', ['outstanding', 'loans', 'walr'], 'group4'),
    'D_WALR_Fresh': ('Lending rate on fresh rupee loans (WALR, %)', ['fresh', 'loans', 'walr'], 'group4'),
    'D_TD_OS': ('Rate on outstanding rupee term deposits (%)', ['outstanding', 'term deposit'], 'group4'),
    'D_TD_Fresh': ('Rate on fresh rupee term deposits (%)', ['fresh', 'term deposit'], 'group4'),
    'D_MCLR_Bank': ('Bank-wise 1-year MCLR (%)', ['bank wise', 'mclr'], 'bank'),
    'D_MCLR_Group': ('Bank group-wise 1-year MCLR (%)', ['groupwise mclr'], 'mclr_group'),
    'D_Benchmark': ('Share of outstanding floating rate loans by benchmark (%)', ['benchmark share'], 'benchmark'),
    'D_Sector_OS': ('Sector-wise lending rate, outstanding rupee loans (%)', ['sector', 'outstanding'], 'sector'),
    'D_Sector_Fresh': ('Sector-wise lending rate, fresh rupee loans (%)', ['sector', 'fresh'], 'sector'),
}

MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']


def fail(msg):
    raise SystemExit('STOPPED: ' + msg)


def clean(x):
    return ' '.join(str(x).split()) if x is not None else ''


def month_end(x):
    """Month-end date for a date cell or text such as 'May-2016' / 'Sept-16'; otherwise None."""
    if isinstance(x, (dt.datetime, dt.date)):
        y, m = x.year, x.month
    elif isinstance(x, str):
        hit = re.match(r'^\s*([A-Za-z]{3,9})[-.\s]+(\d{4}|\d{2})\s*$', x)
        if not hit or hit.group(1)[:3].lower() not in MONTHS:
            return None
        m = MONTHS.index(hit.group(1)[:3].lower()) + 1
        y = int(hit.group(2))
        y += 2000 if y < 100 else 0
    else:
        return None
    return dt.date(y, m, calendar.monthrange(y, m)[1])


def number(x):
    if isinstance(x, bool) or x is None:
        return None
    if isinstance(x, (int, float)):
        return float(x)
    try:
        return float(str(x).strip())
    except ValueError:
        return None


def find_sheet(wb, words):
    hits = [n for n in wb.sheetnames if all(w in n.lower() for w in words)]
    if len(hits) != 1:
        fail(f'expected one RBI sheet matching {words}, found {hits}. RBI may have renamed a sheet.')
    return [list(r) for r in wb[hits[0]].iter_rows(values_only=True)]


def month_rows(rows, start, label_col):
    out = []
    for r in rows[start:]:
        d = month_end(r[label_col]) if len(r) > label_col else None
        if d:
            out.append((d, r))
    dates = [d for d, _ in out]
    if len(out) < 12 or dates != sorted(set(dates)):
        fail('month column is short, repeated or out of order')
    return out


def header_row(rows, test):
    for i, r in enumerate(rows[:12]):
        if test([clean(x).lower() for x in r]):
            return i
    fail('header row not found in an RBI sheet')


def parse(path):
    """Return {tab: (headers, [rows])}; dates are datetime.date, blanks are None."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
    data = {}
    for tab, (_, words, kind) in TABLES.items():
        rows = find_sheet(wb, words)
        if kind == 'group4':
            h = header_row(rows, lambda c: all(g in c for g in GROUP_HEADS))
            low = [clean(x).lower() for x in rows[h]]
            cols = [low.index(g) for g in GROUP_HEADS]
            label = next(i for i, x in enumerate(low) if x.startswith('month'))
            body = [[d] + [number(r[c]) for c in cols] for d, r in month_rows(rows, h + 1, label)]
            data[tab] = (['Month'] + GROUPS, body)
        elif kind in ('mclr_group', 'benchmark'):
            sub = ['min', 'max', 'median'] if kind == 'mclr_group' else ['base rate', 'mclr', 'eblr', 'others', 'total']
            names = ['Min', 'Max', 'Median'] if kind == 'mclr_group' else ['Base Rate', 'MCLR', 'EBLR', 'Others', 'Total']
            h = header_row(rows, lambda c: all(g in c for g in GROUP_HEADS))
            top = [clean(x).lower() for x in rows[h]]
            second = [clean(x).lower() for x in rows[h + 1]]
            cols = []
            for g in GROUP_HEADS:
                first = top.index(g)
                if second[first:first + len(sub)] != sub:
                    fail(f'{tab}: sub-headings under "{g}" are not {sub}')
                cols += list(range(first, first + len(sub)))
            label = next(i for i, x in enumerate(top + second) if 'month' in x) % len(top)
            body = [[d] + [number(r[c]) for c in cols] for d, r in month_rows(rows, h + 2, label)]
            data[tab] = (['Month'] + [f'{g} {n}' for g in GROUPS for n in names], body)
        elif kind == 'sector':
            h = header_row(rows, lambda c: any(x.endswith('month') for x in c) and any('msme' in x for x in c))
            low = [clean(x).lower() for x in rows[h]]
            label = next(i for i, x in enumerate(low) if x.endswith('month'))
            cols = [i for i, x in enumerate(low) if x and i != label]
            body = [[d] + [number(r[c]) for c in cols] for d, r in month_rows(rows, h + 1, label)]
            data[tab] = (['Month'] + [clean(rows[h][c]) for c in cols], body)
        else:  # bank-wise MCLR
            h = header_row(rows, lambda c: 'banks' in c)
            name_col = [clean(x).lower() for x in rows[h]].index('banks')
            cols = [(i, month_end(x)) for i, x in enumerate(rows[h]) if i > name_col and month_end(x)]
            dates = [d for _, d in cols]
            if len(cols) < 100 or dates != sorted(set(dates)):
                fail('bank-wise MCLR month headings are short, repeated or out of order')
            group, body = None, []
            for r in rows[h + 1:]:
                mark, name = clean(r[name_col - 1]), clean(r[name_col])
                if re.match(r'^\([A-Z]\)$', mark):
                    low = name.lower()
                    group = 'PSB' if 'public' in low else 'Private' if 'private' in low else 'Foreign' if 'foreign' in low else name
                elif group and name and number(r[name_col - 1]) is not None:
                    body.append([f'{group}|{name}', group, name] + [number(r[i]) for i, _ in cols])
            if len({b[0] for b in body}) != len(body):
                fail('a bank appears twice within one group in the bank-wise MCLR sheet')
            data[tab] = (['Key', 'Group', 'Bank'] + dates, body)
    wb.close()
    return data


def serial(d):
    return float((d - dt.date(1899, 12, 30)).days)


def to_cell(x):
    return serial(x) if isinstance(x, dt.date) else x


def read_tab(ws):
    """Existing contents of a data tab as {(row key, column key): value}."""
    last_r = ws.Cells(ws.Rows.Count, 1).End(-4162).Row  # xlUp
    last_c = ws.Cells(3, ws.Columns.Count).End(-4159).Column  # xlToLeft
    if last_r < 4 or last_c < 2:
        return {}
    block = ws.Range(ws.Cells(3, 1), ws.Cells(last_r, last_c)).Value2
    heads = block[0]
    out = {}
    for row in block[1:]:
        for h, v in zip(heads[1:], row[1:]):
            if isinstance(v, float):
                out[(row[0], h)] = v
    return out


def label(x):
    if isinstance(x, float) and x > 30000:
        return (dt.date(1899, 12, 30) + dt.timedelta(days=int(x))).strftime('%b-%y')
    if isinstance(x, float):
        return f'{x:g}'
    return str(x)


def write_tab(ws, tab, headers, body):
    title = TABLES[tab][0]
    old = read_tab(ws)
    ws.Range(ws.Cells(1, 1), ws.Cells(ws.Rows.Count, ws.Columns.Count)).ClearContents()
    ws.Cells(1, 1).Value = title
    values = [tuple(to_cell(x) for x in headers)] + [tuple(to_cell(x) for x in r) for r in body]
    n_r, n_c = len(values), len(headers)
    ws.Range(ws.Cells(3, 1), ws.Cells(2 + n_r, n_c)).Value2 = tuple(values)
    bank = tab == 'D_MCLR_Bank'
    first_num_col = 4 if bank else 2
    ws.Range(ws.Cells(4, first_num_col), ws.Cells(2 + n_r, n_c)).NumberFormat = '0.00'
    if bank:
        ws.Range(ws.Cells(3, 4), ws.Cells(3, n_c)).NumberFormat = 'mmm-yy'
    else:
        ws.Range(ws.Cells(4, 1), ws.Cells(2 + n_r, 1)).NumberFormat = 'mmm-yy'
    ws.Range(ws.Cells(1, 1), ws.Cells(3, n_c)).Font.Bold = True
    new = {}
    for row in values[1:]:
        for h, v in zip(values[0][1:], row[1:]):
            if isinstance(v, float):
                new[(row[0], h)] = v
    changes = []
    for key, v in old.items():
        w = new.get(key)
        if w is None or abs(w - v) > 0.0051:  # RBI quotes 2 decimals; ignore rounding noise
            row_key, col_key = key
            if bank:  # row is the bank, column is the month
                month, item = label(col_key), label(row_key)
            else:
                month, item = label(row_key), label(col_key)
            changes.append((tab, month, item, v, w if w is not None else 'removed'))
    return changes


def fit_axes(wb):
    """Keep each chart's usual axis limits; widen only if a value would fall outside."""
    ws = wb.Worksheets('Checks')
    charts = wb.Worksheets('Charts')
    start = ws.Range('AxisTable')
    notes = []
    for i in range(1, start.Rows.Count + 1):
        name, group, lo, hi = [start.Cells(i, k).Value2 for k in range(1, 5)]
        if not name:
            continue
        ch = charts.ChartObjects(name).Chart
        group = int(group)
        vals = []
        for k in range(1, ch.SeriesCollection().Count + 1):
            s = ch.SeriesCollection(k)
            if s.AxisGroup == group:
                vals += [v for v in s.Values if isinstance(v, float) and v > 0]
        ax = ch.Axes(2, group)
        if isinstance(lo, float):
            new_lo = lo if not vals or min(vals) >= lo else math.floor(min(vals) * 2) / 2
            ax.MinimumScale = new_lo
            if new_lo != lo:
                notes.append(f'{name}: lower axis limit widened to {new_lo}')
        if isinstance(hi, float):
            new_hi = hi if not vals or max(vals) <= hi else math.ceil(max(vals) * 2) / 2
            ax.MaximumScale = new_hi
            if new_hi != hi:
                notes.append(f'{name}: upper axis limit widened to {new_hi}')
    return notes


def place_spread_labels(wb):
    """Spread charts: put the label of the higher line above the point and the lower one below."""
    charts = wb.Worksheets('Charts')
    for name in ('cht_spread_psb', 'cht_spread_private'):
        ch = charts.ChartObjects(name).Chart
        a, b = ch.SeriesCollection(1), ch.SeriesCollection(2)
        va, vb = list(a.Values), list(b.Values)
        for i, (x, y) in enumerate(zip(va, vb), 1):
            if not isinstance(x, float) or not isinstance(y, float):
                continue
            for series, above in ((a, x >= y), (b, y > x)):
                p = series.Points(i)
                if p.HasDataLabel:
                    p.DataLabel.Position = 0 if above else 1


def find_input(arg):
    if arg:
        if not os.path.isfile(arg):
            fail(f'file not found: {arg}')
        return os.path.abspath(arg)
    files = []
    if os.path.isdir(INBOX):
        files = [os.path.join(INBOX, f) for f in os.listdir(INBOX) if f.lower().endswith('.xlsx') and not f.startswith('~')]
    hits = []
    for f in files:
        wb = openpyxl.load_workbook(f, read_only=True)
        if any('mclr' in n.lower() for n in wb.sheetnames):
            hits.append(f)
        wb.close()
    if len(hits) != 1:
        fail(f'put exactly one RBI rates file in "{INBOX}" (found {len(hits)}), or give the file path.')
    return hits[0]


def file_copy(path, latest):
    """Save the RBI file in the source folder as 'YYYY-MM Lending and Deposit Rates.xlsx'."""
    os.makedirs(SOURCES, exist_ok=True)
    stem = f'{latest:%Y-%m} Lending and Deposit Rates'
    target, n = os.path.join(SOURCES, stem + '.xlsx'), 1
    while os.path.exists(target):
        if open(target, 'rb').read() == open(path, 'rb').read():
            return target
        n += 1
        target = os.path.join(SOURCES, f'{stem} (version {n}).xlsx')
    shutil.copyfile(path, target)
    return target


def fill(wb, data, source_name):
    """Write parsed data into an open workbook, recalculate and tidy the charts."""
    xl = wb.Application
    changes = []
    for tab, (headers, body) in data.items():
        changes += write_tab(wb.Worksheets(tab), tab, headers, body)
        wb.Worksheets(tab).Cells(2, 1).Value = 'Source: ' + source_name
    log = wb.Worksheets('Change Log')
    log.Range('A4:F100000').ClearContents()
    log.Range('A2').Value = (f'Last refresh {dt.datetime.now():%d-%b-%Y %H:%M} from {source_name}: '
                             f'{len(changes)} earlier values changed.')
    if changes:
        block = tuple((t, "'" + m, i, o, n, (n - o) if isinstance(n, float) else None) for t, m, i, o, n in changes[:20000])
        log.Range(log.Cells(4, 1), log.Cells(3 + len(block), 6)).Value2 = block
    wb.Worksheets('Control').Range('SourceFile').Value = source_name
    wb.Worksheets('Control').Range('RefreshedOn').Value2 = serial(dt.date.today())
    xl.CalculateFull()
    notes = fit_axes(wb)
    place_spread_labels(wb)
    return changes, notes


def summary(wb):
    ws = wb.Worksheets('Checks')
    out = []
    for row in ws.Range('CheckTable').Value2:
        if row[0]:
            out.append((row[0], row[1], row[2], row[3]))
    return out


def update_workbook(path, data, latest, args):
    """Open the workbook in a private Excel session, refresh it and save."""
    import win32com.client as w32
    xl = w32.DispatchEx('Excel.Application')
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(os.path.abspath(args.workbook), UpdateLinks=0)
        if wb.ReadOnly:
            fail('the workbook is open elsewhere. Close it in Excel and run again.')
        previous = wb.Worksheets('D_MCLR_Group')
        last_r = previous.Cells(previous.Rows.Count, 1).End(-4162).Row
        if last_r >= 4 and serial(latest) < previous.Cells(last_r, 1).Value2:
            fail(f'this file ends {latest:%b-%y}, which is older than the data already in the workbook.')
        name = os.path.basename(path if args.no_file else file_copy(path, latest))
        changes, notes = fill(wb, data, name)
        checks = summary(wb)
        wb.Worksheets('Control').Activate()
        wb.Save()
        return name, changes, notes, checks
    finally:
        xl.Quit()  # alerts are off, so anything unsaved is discarded


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('rbi_file', nargs='?', help='RBI rates file; default is the one in the Inbox folder')
    ap.add_argument('--workbook', default=WORKBOOK)
    ap.add_argument('--no-file', action='store_true', help='do not copy or move the RBI file (for testing)')
    args = ap.parse_args()

    path = find_input(args.rbi_file)
    data = parse(path)
    latest = max(data['D_MCLR_Bank'][0][3:])
    latest_group = data['D_MCLR_Group'][1][-1][0]
    if latest != latest_group:
        fail(f'bank-wise MCLR ends {latest:%b-%y} but group-wise MCLR ends {latest_group:%b-%y}')

    import pywintypes
    for attempt in (1, 2, 3):
        try:
            name, changes, notes, checks = update_workbook(path, data, latest, args)
            break
        except pywintypes.com_error as e:
            # Excel sometimes rejects a call while it is busy; nothing has been saved, so start again
            if e.hresult != -2147418111 or attempt == 3:
                raise
            time.sleep(5)

    if not args.no_file and os.path.dirname(path) == os.path.abspath(INBOX):
        os.remove(path)  # the filed copy now holds it

    print(f'Refreshed from {name}. Latest MCLR month: {latest:%b-%Y}.')
    print(f'Earlier values changed by RBI: {len(changes)} (see the Change Log tab).')
    for n in notes:
        print('Note:', n)
    for item, found, expected, status in checks:
        print(f'  {status:6} {item}: {label(found)} (expected {label(expected)})')


if __name__ == '__main__':
    sys.exit(main())
