"""Monthly refresh of 'NBFC Credit by Sector.xlsx' from RBI's 'Sectoral Deployment of Credit by NBFC' Excel file.

How to use
    1. Save RBI's download (any file name) in '2 RBI Source Data\\Inbox'. Several months can go in together.
       Releases: https://www.rbi.org.in/scripts/Data_Sectoral_Deployment_NBFC.aspx  ('Statement' link)
    2. Close the workbook in Excel.
    3. Run:  python refresh_nbfc.py
       (or give files:  python refresh_nbfc.py "C:\\path\\to\\file.xlsx")
    Without a new file it simply rebuilds the data from the files already saved.

Each RBI file shows five dates (two years ago, the March before last, a year ago, last March, the month itself).
Outstanding credit for a date comes from the latest file that shows it. Year-on-year growth comes from one
file for both ends: the month's own file, or for a date with no file of its own (the Marches and the earlier
years) the latest file that has it and the date a year before. 'A year ago' figures beside the report month
(Summary and Banks vs NBFC tabs) are the comparison printed in that month's own file. Where a later file shows
an earlier date differently by more than 0.5% (RBI moving lending between sectors), it is listed on the
Restated tab; months published before the change stay as first published.
Figures are Rs billion (RBI's Rs crore / 100). Needs Windows, Microsoft Excel, openpyxl and pywin32.
"""
import argparse
import calendar
import datetime as dt
import glob
import os
import re
import shutil
import sys
import time

import openpyxl

sys.dont_write_bytecode = True
from refresh_rates import INBOX, ROOT, fail, label, serial
from refresh_sectoral import CODE, all_sources as bank_sources, calculate, heading_date, key_statement1, normal, wait

WORKBOOK = os.path.join(ROOT, '1 Master Workbooks', 'NBFC Credit by Sector.xlsx')
BANK_BOOK = os.path.join(ROOT, '1 Master Workbooks', 'Gross Bank Credit by Major Sectors (new).xlsx')
SOURCES = os.path.join(ROOT, '2 RBI Source Data', 'NBFC Credit')
FIRST_RELEASE = dt.date(2026, 5, 31)  # RBI's monthly NBFC releases start with May 2026

# (row id, code, name shown, start of RBI's row name, parent). Longer names must come before shorter ones.
ROWS = [('total', '', 'NBFC Credit', 'nbfc credit', None),
        ('agri', '1', 'Agriculture and Allied Activities', 'agriculture', 'total'),
        ('industry', '2', 'Industry', 'industry', 'total'),
        ('infra', '2.1', 'Infrastructure', 'infrastructure', 'industry'),
        ('power', '2.1.1', 'Power', 'power', 'infra'),
        ('services', '3', 'Services', 'services', 'total'),
        ('transport', '3.1', 'Transport Operators', 'transport operators', 'services'),
        ('trade', '3.2', 'Trade', 'trade', 'services'),
        ('cre', '3.3', 'Commercial Real Estate', 'commercial real estate', 'services'),
        ('retail', '4', 'Retail Loans', 'retail loans', 'total'),
        ('housing', '4.1', 'Housing Loans (incl. HFCs)', 'housing loans', 'retail'),
        ('vehicle', '4.2', 'Vehicle Loans', 'vehicle', 'retail'),
        ('gold', '4.3', 'Loans against Gold Jewellery', 'loans against gold', 'retail'),
        ('durables', '4.4', 'Consumer Durables', 'consumer durables', 'retail'),
        ('other', '5', 'Other Loans', 'other loans', 'total')]
MAJOR = [k for k, _, _, _, parent in ROWS if parent == 'total']

# NBFC row -> bank row id in the bank sectoral workbook, for the comparison tab
BANK_MAP = [('total', 'I:gbc', 'Total credit', 'Gross bank credit'),
            ('agri', 'I:agri', 'Agriculture', 'Agriculture'),
            ('industry', 'I:ind', 'Industry', 'Industry'),
            ('services', 'I:serv', 'Services', 'Services'),
            ('retail', 'I:pl', 'Retail', 'Personal loans'),
            ('housing', 'I:pl_housing', 'Housing', 'Housing'),
            ('vehicle', 'I:pl_vehicle', 'Vehicle', 'Vehicle'),
            ('gold', 'I:pl_gold', 'Gold loans', 'Gold loans'),
            ('', 'I:nbfc', 'Bank credit to NBFCs', 'Bank credit to NBFCs')]


def month_end(y, m):
    return dt.date(y, m, calendar.monthrange(y, m)[1])


def year_before(d):
    return month_end(d.year - 1, d.month)


def is_nbfc(path):
    """True for RBI's NBFC sectoral statement (used by the other scripts to leave it alone)."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
    except Exception:
        return False
    try:
        for i, r in enumerate(wb.worksheets[0].iter_rows(values_only=True)):
            text = ' '.join(str(c) for c in r if c is not None).lower()
            if 'sectoral deployment' in text and 'nbfc' in text:
                return True
            if i >= 7:
                break
        return False
    finally:
        wb.close()


def row_key(raw):
    name = re.sub(r'^\s*\d+(\.\d+)*\.?\s*', '', raw.split('\n')[0])
    name = normal(name)
    return next((k for k, _, _, start, _ in ROWS if name.startswith(start)), None)


def growth_heading(text):
    """'Oct 2026 / Oct 2025' -> month-end of the first date."""
    hit = re.match(r'^\s*([A-Za-z]{3})[a-z]*\.?\s+(\d{4})\s*/', str(text or ''))
    if not hit:
        return None
    months = 'jan feb mar apr may jun jul aug sep oct nov dec'.split()
    if hit.group(1).lower() not in months:
        return None
    return month_end(int(hit.group(2)), months.index(hit.group(1).lower()) + 1)


def read_file(path):
    """{'month': latest month-end, 'rows': [observations]} for one RBI NBFC statement."""
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    wb.close()
    top = ' '.join(str(c) for r in rows[:10] for c in r if c is not None).lower()
    if 'crore' not in top:
        raise ValueError('the statement is no longer headed in Rs crore')
    for head, r in enumerate(rows[:15]):
        cols = {j: heading_date(c) for j, c in enumerate(r) if heading_date(c)}
        if len(cols) >= 3:
            break
    else:
        raise ValueError('date headings not found')
    cols = {j: month_end(d.year, d.month) for j, d in cols.items()}
    if len(set(cols.values())) != len(cols):
        raise ValueError('two columns carry the same month')
    today, first = max(cols.values()), min(cols)
    if year_before(today) not in cols.values():
        raise ValueError(f'no year-ago column for {today}')
    published = {}  # month-end -> column of RBI's own year-on-year percentage
    for r in rows[:head + 3]:
        for j, c in enumerate(r):
            if growth_heading(c):
                published[growth_heading(c)] = j
    found, unknown = {}, []
    for r in rows[head + 1:]:
        texts = [str(c).strip() for c in r[:first] if c is not None and str(c).strip()]
        values = {d: r[j] for j, d in cols.items() if j < len(r) and isinstance(r[j], (int, float))}
        if not texts or not values:
            continue
        raw = ' '.join(texts)
        key = row_key(raw)
        if key is None:
            unknown.append(raw[:60])
            continue
        if key in found:
            raise ValueError(f'two rows read as "{key}": {raw[:60]}')
        if len(values) != len(cols):
            raise ValueError(f'"{raw[:40]}" has figures for only some dates')
        pct = {d: r[j] / 100 for d, j in published.items() if j < len(r) and isinstance(r[j], (int, float))}
        found[key] = ({d: v / 100 for d, v in values.items()}, pct)
    if unknown:
        raise ValueError(f'rows not recognised (RBI may have added or renamed them): {unknown[:5]}')
    missing = [k for k, *_ in ROWS if k not in found]
    if missing:
        raise ValueError(f'rows missing: {missing}')
    for d in cols.values():
        parts = sum(found[k][0][d] for k in MAJOR)
        if abs(parts - found['total'][0][d]) > max(1.0, found['total'][0][d] * 0.001):
            raise ValueError(f'{d:%b-%y}: the five sectors add to {parts:,.0f}, total is {found["total"][0][d]:,.0f}')
    name = os.path.basename(path)
    out = []
    for key, (levels, pct) in found.items():
        for d, level in levels.items():
            before = year_before(d)
            base = levels.get(before)
            p = pct.get(d)
            if base and p is not None and abs(level / base - 1 - p) > 0.0015:
                raise ValueError(f'{key} {d:%b-%y}: growth works out to {level / base - 1:.1%}, RBI shows {p:.1%}')
            out.append(dict(file_month=today, id=key, date=d, level=level, base=base, published=p, source=name))
    return dict(month=today, rows=out)


def read(path):
    try:
        return read_file(path)
    except Exception as e:
        fail(f'cannot read {os.path.basename(path)}: {e}')


def all_sources():
    return sorted(f for f in glob.glob(os.path.join(SOURCES, '*.xlsx')) if not os.path.basename(f).startswith('~'))


def latest_per_month():
    files = {}
    for path in all_sources():
        item = read(path)
        files[item['month']] = item  # a later file name for the same month wins
    return files


def bank_year_earlier(path):
    """{bank row id: growth a year earlier, as printed in this month's RBI sectoral file} (its comparison column)."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = next(w for w in wb.worksheets if re.match(r'^\s*statement\s*(1|i)\s*$', w.title, re.I))
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    for head, r in enumerate(rows[:12]):
        cols = {j: heading_date(c) for j, c in enumerate(r) if heading_date(c)}
        if len(cols) >= 3:
            break
    else:
        return {}
    today, first = max(cols.values()), min(cols)
    column = None  # the percentage column headed '<a year ago> / <two years ago>'
    for r in rows[:head + 3]:
        for j, c in enumerate(r):
            if isinstance(c, str) and '/' in c:
                d = heading_date(c.split('/')[0].strip())
                if d and (d.year, d.month) == (today.year - 1, today.month) and column is None:
                    column = j
    if column is None:
        return {}
    wanted, out = {m[1] for m in BANK_MAP}, {}
    for r in rows[head + 1:]:
        texts = [str(c).strip() for c in r[:first] if c is not None and str(c).strip()]
        if not texts:
            continue
        raw = ' '.join(texts)
        if normal(raw).startswith('priority sector'):
            break
        hit = CODE.match(raw)
        key = key_statement1(False, normal(raw[hit.end():] if hit else raw))
        rid = 'I:' + key if key else None
        if rid in wanted and rid not in out and column < len(r) and isinstance(r[column], (int, float)):
            out[rid] = r[column] / 100
    return out


def bank_figures():
    """Bank growth by sector: [(date, row id, growth, growth a year earlier from that month's file)].

    Growth comes from the bank sectoral workbook. The year-earlier figure comes from the month's own RBI
    file, so that 'now against a year ago' matches RBI's release and the banking report.
    """
    if not os.path.isfile(BANK_BOOK):
        return []
    earlier = {}
    for path in bank_sources():
        stamp = re.match(r'(\d{4})-(\d{2})-\d{2}', os.path.basename(path))
        if stamp and int(stamp.group(1)) >= 2025:
            try:
                earlier[(int(stamp.group(1)), int(stamp.group(2)))] = bank_year_earlier(path)
            except Exception as e:
                print(f' note: year-earlier bank growth not read from {os.path.basename(path)}: {e}')
    wb = openpyxl.load_workbook(BANK_BOOK, data_only=True, read_only=True)
    rows = list(wb['Growth'].iter_rows(min_row=4, values_only=True))
    wb.close()
    heads = rows[0]
    wanted = {m[1] for m in BANK_MAP}
    out = []
    for r in rows[2:]:
        if r[2] in wanted:
            for d, v in zip(heads[4:], r[4:]):
                if isinstance(v, float) and d is not None:
                    d = d.date() if isinstance(d, dt.datetime) else dt.date(1899, 12, 30) + dt.timedelta(days=int(d))
                    if d >= dt.date(2024, 1, 1):
                        out.append((d, r[2], v, earlier.get((d.year, d.month), {}).get(r[2])))
    return out


def restatements(files):
    """Dates that the latest file showing them gives differently (over 0.5%) from the first file that showed them."""
    seen = {}
    for month in sorted(files):
        for r in files[month]['rows']:
            seen.setdefault((r['date'], r['id']), []).append((month, r['level']))
    names = {k: n for k, _, n, _, _ in ROWS}
    order = [k for k, *_ in ROWS]
    out = []
    for (d, key), values in sorted(seen.items(), key=lambda x: (x[0][0], order.index(x[0][1]))):
        (first_month, first), (last_month, last) = values[0], values[-1]
        if abs(last - first) > max(1.0, abs(first) * 0.005):
            changed = next(m for m, v in values if abs(v - first) > max(1.0, abs(first) * 0.005))
            out.append((d, names[key], first, last, last - first, first_month, changed))
    return out


def table_values(wb, name):
    return {(r[2], d): r[4 + i]
            for table in [wb.Worksheets(name).Range('A4:BL20').Value2]
            for r in table[2:] if r[2]
            for i, d in enumerate(table[0][4:]) if isinstance(d, float)}


def fit_charts(wb):
    """Point every time-series chart at the columns that hold data (up to 13)."""
    ws = wb.Worksheets('Charts')
    points = int(ws.Range('ChartPoints').Value2)
    if points < 1:
        fail('there is no month with year-on-year growth to chart')
    last = chr(ord('A') + points)
    for key, *_ in ROWS:
        chart = ws.ChartObjects('cht_' + key).Chart
        row = int(ws.Range('Row_' + key).Row)
        for i, r in ((1, row), (2, row + 1)):
            s = chart.SeriesCollection(i)
            s.XValues = ws.Range(f'B5:{last}5')
            s.Values = ws.Range(f'B{r}:{last}{r}')
        # keep the bars in the lower half and the growth line above them; the data labels carry the figures
        levels, growth = ([v for v in ws.Range(f'B{r}:O{r}').Value2[0][:points] if isinstance(v, float)]
                          for r in (row, row + 1))
        if not levels or not growth:
            continue
        axis = chart.Axes(2, 1)
        axis.MinimumScale = 0
        axis.MaximumScale = max(levels) * 1.85
        band = max(max(growth) - min(growth), 0.04) / 0.27
        low = min(growth) - 0.65 * band
        other = chart.Axes(2, 2)
        other.MaximumScale = low + band
        other.MinimumScale = low
        for a in (axis, other):
            a.TickLabelPosition = -4142
            a.Format.Line.Visible = 0
            a.HasMajorGridlines = False
    # NBFC-and-bank trend lines: same months, with the higher figure labelled above and the lower below
    bank = wb.Worksheets('Banks vs NBFC')
    top = int(bank.Range('TrendRow').Row)
    for key, rows in (('cht_bank_total', (top + 1, top + 2)), ('cht_bank_retail', (top + 3, top + 4))):
        chart = ws.ChartObjects(key).Chart
        values = [bank.Range(f'B{r}:O{r}').Value2[0][:points] for r in rows]
        for i, r in enumerate(rows):
            s = chart.SeriesCollection(i + 1)
            s.XValues = bank.Range(f'B{top}:{last}{top}')
            s.Values = bank.Range(f'B{r}:{last}{r}')
            for p, (mine, other) in enumerate(zip(values[i], values[1 - i]), 1):
                if isinstance(mine, float) and isinstance(other, float) and s.Points(p).HasDataLabel:
                    s.Points(p).DataLabel.Position = 0 if mine > other or (mine == other and i == 0) else 1
    return points


def fill(wb, files, bank, note):
    xl = wb.Application
    before = {n: table_values(wb, n) for n in ('Levels', 'Growth')}
    xl.Calculation = -4135  # manual while writing
    obs = []
    for month in sorted(files):
        for r in files[month]['rows']:
            obs.append((serial(r['file_month']), r['id'], serial(r['date']), r['level'], r['base'], r['published'],
                        r['source']))
    ws = wb.Worksheets('D_Obs')
    ws.Range('A4:G6000').ClearContents()
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + len(obs), 7)).Value2 = tuple(obs)
    ws = wb.Worksheets('D_Bank')
    ws.Range('A4:D6000').ClearContents()
    if bank:
        ws.Range(ws.Cells(4, 1), ws.Cells(3 + len(bank), 4)).Value2 = tuple((serial(d), k, v, p) for d, k, v, p in bank)
    dates = sorted({r[2] for r in obs})
    if len(dates) > 60:
        dates = dates[-60:]
    header = tuple(dates) + ('',) * (60 - len(dates))
    for name in ('Levels', 'Growth'):
        wb.Worksheets(name).Range('E4:BL4').Value2 = (header,)
    restated = [(serial(d), n, a, b, c, serial(f), serial(m)) for d, n, a, b, c, f, m in restatements(files)][:490]
    ws = wb.Worksheets('Restated')
    ws.Range('A4:G500').ClearContents()
    if restated:
        ws.Range(ws.Cells(4, 1), ws.Cells(3 + len(restated), 7)).Value2 = tuple(restated)
    wb.Worksheets('Control').Range('SourceNote').Value = note
    wb.Worksheets('Control').Range('RefreshedOn').Value2 = serial(dt.date.today())
    calculate(xl)
    changes = []
    for name, tol in (('Levels', 0.05), ('Growth', 0.0005)):
        after = table_values(wb, name)
        names = {k: n for k, _, n, _, _ in ROWS}
        for (key, d), old in before[name].items():
            new = after.get((key, d))
            if isinstance(old, float) and (not isinstance(new, float) or abs(old - new) > tol):
                shown = (lambda x: f'{x:.2%}') if name == 'Growth' else (lambda x: f'{x:,.1f}')
                changes.append((d, names[key], 'Growth' if name == 'Growth' else 'Rs billion', shown(old),
                                shown(new) if isinstance(new, float) else 'removed'))
    log = wb.Worksheets('Change Log')
    log.Range('A4:E3000').ClearContents()
    log.Range('A2').Value = f'Last refresh {dt.datetime.now():%d-%b-%Y %H:%M}: {len(changes)} earlier figures changed.'
    if changes:
        block = tuple(changes[:2900])
        log.Range(log.Cells(4, 1), log.Cells(3 + len(block), 5)).Value2 = block
    points = fit_charts(wb)
    calculate(xl)
    xl.Calculation = -4105
    wait(xl)
    return len(obs), changes, points


def summary(wb):
    return [tuple(r[:4]) for r in wb.Worksheets('Checks').Range('CheckTable').Value2 if r[0]]


def update_workbook(files, bank, note, workbook):
    import win32com.client as w32
    xl = w32.DispatchEx('Excel.Application')
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(os.path.abspath(workbook), UpdateLinks=0)
        if wb.ReadOnly:
            fail('the workbook is open elsewhere. Close it in Excel and run again.')
        wait(xl)
        _, changes, points = fill(wb, files, bank, note)
        checks = summary(wb)
        wb.Worksheets('Control').Activate()
        wb.Save()
        return changes, checks, points
    finally:
        xl.Quit()  # alerts are off, so anything unsaved is discarded


def file_copy(path, item):
    stem = f'{item["month"]:%Y-%m-%d} NBFC Credit'
    os.makedirs(SOURCES, exist_ok=True)
    target, n = os.path.join(SOURCES, stem + '.xlsx'), 1
    while os.path.exists(target):
        if open(target, 'rb').read() == open(path, 'rb').read():
            return target
        n += 1
        target = os.path.join(SOURCES, f'{stem} (version {n}).xlsx')
    shutil.copyfile(path, target)
    return target


def note_for(files):
    return f'{len(files)} monthly file(s), latest {max(files):%b-%Y}'


def missing_months(files):
    """Months RBI has released (May-2026 onwards) for which no file is saved."""
    out, d = [], FIRST_RELEASE
    while d < max(files):
        if d not in files:
            out.append(d)
        d = month_end(d.year + d.month // 12, d.month % 12 + 1)
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('rbi_files', nargs='*', help='new RBI files; default: those in the Inbox folder')
    ap.add_argument('--workbook', default=WORKBOOK)
    args = ap.parse_args()

    new = [os.path.abspath(p) for p in args.rbi_files]
    inbox = []
    if not new and os.path.isdir(INBOX):
        inbox = [os.path.join(INBOX, f) for f in sorted(os.listdir(INBOX))
                 if f.lower().endswith('.xlsx') and not f.startswith('~') and is_nbfc(os.path.join(INBOX, f))]
        new = inbox
    for p in new:
        if not os.path.isfile(p):
            fail(f'file not found: {p}')
    parsed = {p: read(p) for p in new}  # read all new files before filing any of them
    filed = [file_copy(p, item) for p, item in parsed.items()]
    files = latest_per_month()
    if not files:
        fail(f'no RBI NBFC file found; put one in "{INBOX}"')
    bank = bank_figures()
    import pywintypes
    for attempt in (1, 2, 3, 4):
        try:
            changes, checks, points = update_workbook(files, bank, note_for(files), args.workbook)
            break
        except (pywintypes.com_error, AttributeError):  # Excel busy: nothing saved, start again
            if attempt == 4:
                raise
            time.sleep(10)
    for p in inbox:
        os.remove(p)  # the filed copy now holds it

    print(f'Refreshed from {note_for(files)}. Charts show {points} month(s).')
    for p in filed:
        print(' added:', os.path.basename(p))
    gaps = missing_months(files)
    if gaps:
        print(' released months with no file saved:', ', '.join(f'{d:%b-%y}' for d in gaps))
    print(f'Earlier figures changed: {len(changes)} (see the Change Log tab).')
    restated = restatements(files)
    if restated:
        print(f' RBI restated {len(restated)} earlier figures (see the Restated tab): '
              + ', '.join(sorted({r[1] for r in restated})))
    for item, found, expected, status in checks:
        print(f'  {status:6} {item}: {label(found)}' + (f' (expected {label(expected)})' if expected not in (None, '') else ''))


if __name__ == '__main__':
    sys.exit(main())
