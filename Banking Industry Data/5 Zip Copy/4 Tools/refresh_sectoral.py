"""Monthly refresh of 'Gross Bank Credit by Major Sectors (new).xlsx' from RBI's
'Sectoral Deployment of Bank Credit' Excel file.

How to use
    1. Save RBI's download (any file name) in '2 RBI Source Data\\Inbox'.
    2. Close the workbook in Excel.
    3. Run:  python refresh_sectoral.py
       (or give a file:  python refresh_sectoral.py "C:\\path\\to\\file.xlsx")
    Without a new file it simply rebuilds the data from the files already saved.

Months up to the 'history' date on the Control tab are carried from the old workbook, which holds
RBI's later restatements. Later months come from each month's own file: the level is that file's
current column and growth compares it with the year-ago column of the same file.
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
from refresh_rates import INBOX, MONTHS, ROOT, fail, label, serial

WORKBOOK = os.path.join(ROOT, '1 Master Workbooks', 'Gross Bank Credit by Major Sectors (new).xlsx')
SOURCES = os.path.join(ROOT, '2 RBI Source Data', 'Sectoral Credit')
SHEET = re.compile(r'^\s*statement\s*(1|2|i|ii)\s*$', re.I)

# Rows are matched by name, because RBI has renumbered them over the years. Order matters.
MAIN = [('gross bank credit', 'gbc'), ('bank credit', 'gbc'), ('non food credit', 'nonfood'), ('food credit', 'food'),
        ('agriculture', 'agri'), ('industry', 'ind'), ('micro and small', 'ind_ms'), ('medium', 'ind_med'), ('large', 'ind_large'),
        ('transport operators', 'transport'), ('computer software', 'software'), ('tourism', 'tourism'), ('shipping', 'shipping'),
        ('aviation', 'aviation'), ('professional', 'professional'), ('wholesale trade', 'wholesale'), ('retail trade', 'retail'),
        ('trade', 'trade'), ('commercial real estate', 'cre'), ('non banking financial', 'nbfc'),
        ('housing finance companies', 'hfc'), ('public financial institutions', 'pfi'), ('other services', 'oth_serv'),
        ('services', 'serv'), ('personal loans', 'pl'), ('consumer durables', 'pl_durables'), ('housing', 'pl_housing'),
        ('advances against fixed', 'pl_fd'), ('advances to individuals', 'pl_shares'), ('credit card', 'pl_card'),
        ('education', 'pl_edu'), ('vehicle', 'pl_vehicle'), ('loans against gold', 'pl_gold'), ('loan against gold', 'pl_gold'),
        ('other personal', 'pl_other')]
PRIORITY = [('agriculture', 'ps_agri'), ('micro and small', 'ps_ms'), ('medium', 'ps_med'), ('manufacturing', 'ps_mfg'),
            ('services', 'ps_serv'), ('housing', 'ps_housing'), ('micro credit', 'ps_micro'), ('education', 'ps_edu'),
            ('renewable', 'ps_renew'), ('social infra', 'ps_social'), ('state sponsored', 'ps_scst'),
            ('weaker sections including', 'ps_weak_pslc'), ('weaker', 'ps_weak'), ('export', 'ps_export'), ('others', 'ps_others')]
INDUSTRY = ['mining', 'food processing', 'sugar', 'edible', 'tea', 'beverage', 'textiles', 'cotton', 'jute', 'man made',
            'other textiles', 'leather', 'wood', 'paper', 'petroleum', 'chemicals and', 'fertiliser', 'drugs',
            'petro chemicals', 'rubber', 'glass', 'cement', 'basic metal', 'iron', 'other metal', 'all engineering',
            'electronics', 'vehicles', 'gems', 'construction', 'infrastructure', 'power', 'telecom', 'roads', 'airports',
            'ports', 'railways', 'other infrastructure', 'other industries']
CODE = re.compile(r'^\s*(\(\s*[ivx]+\s*\)|[IVX]+(?:\s*\.|(?=\s))|\d+(?:\.\d+)*\s*(?:\([a-z]\))?\.?)\s*')
ESSENTIAL = ['I:gbc', 'I:food', 'I:nonfood', 'I:agri', 'I:ind', 'I:serv', 'I:pl', 'II:infrastructure', 'II:total']


def heading_date(x):
    """'Dec.22, 2017', '18.Jan,2019', 'May 30, 2025' -> date; anything else (including 'x / y') -> None."""
    if isinstance(x, dt.datetime):
        return x.date()
    if not isinstance(x, str) or '/' in x:
        return None
    text = x.strip()
    hit = re.match(r'^([A-Za-z]{3,9})\s*[\.\s]\s*(\d{1,2})\s*[,\.]*\s*(\d{4})\W*$', text)
    if hit:
        month, day, year = hit.groups()
    else:
        hit = re.match(r'^(\d{1,2})\s*[\.\- ]\s*([A-Za-z]{3,9})\s*[,\.\- ]+\s*(\d{4})\W*$', text)
        if not hit:
            return None
        day, month, year = hit.groups()
    if month[:3].lower() not in MONTHS:
        return None
    return dt.date(int(year), MONTHS.index(month[:3].lower()) + 1, int(day))


def normal(text):
    text = text.lower().replace('&', ' and ')
    text = re.sub(r'(?<=[a-z\)])\s*\d+(?=\s|$)', ' ', text)  # footnote marks
    return ' '.join(re.sub(r'[^a-z]+', ' ', text).split())


def key_statement1(priority, name):
    return next((k for start, k in (PRIORITY if priority else MAIN) if name.startswith(start)), None)


def key_statement2(name, parent):
    if name.startswith('others'):
        return parent + '/others' if parent else None
    if name.startswith('industr'):
        return 'total'
    return next((k for k in sorted(INDUSTRY, key=len, reverse=True) if name.startswith(k)), None)


def is_sectoral(path):
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
    except Exception:
        return False
    found = sum(bool(SHEET.match(n)) for n in wb.sheetnames)
    wb.close()
    return found >= 2


def read_file(path):
    """{'month': month-end, 'rows': [dict]} for one RBI sectoral file."""
    wb = openpyxl.load_workbook(path, data_only=True)
    sheets = [ws for ws in wb.worksheets if SHEET.match(ws.title)]
    if len(sheets) != 2:
        raise ValueError(f'expected two statement sheets, found {[w.title for w in wb.worksheets]}')
    name = os.path.basename(path)
    out, months, unknown = [], [], []
    for number_, ws in enumerate(sheets, 1):
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        for head, r in enumerate(rows[:12]):
            cols = {j: heading_date(c) for j, c in enumerate(r) if heading_date(c)}
            if len(cols) >= 3:
                break
        else:
            raise ValueError('date headings not found')
        today = max(cols.values())
        current = min(j for j, d in cols.items() if d == today)
        near = [(abs((today - d).days - 364), j) for j, d in cols.items() if j <= current and 340 <= (today - d).days <= 392]
        if not near:
            raise ValueError(f'no year-ago column for {today}')
        year_ago = min(near)[1]
        first = min(cols)
        priority, parent, seen = False, None, set()
        for r in rows[head + 1:]:
            texts = [str(c).strip() for c in r[:first] if c is not None and str(c).strip()]
            if not texts:
                continue
            raw = ' '.join(texts)
            hit = CODE.match(raw)
            code = hit.group(1).replace(' ', '').rstrip('.') if hit else ''
            row_name = normal(raw[hit.end():] if hit else raw)
            if number_ == 1 and (row_name.startswith('priority sector') or code.startswith('(') or re.match(r'^5\.', code)):
                priority = True
                if row_name.startswith('priority sector'):
                    continue
            a = r[current] if current < len(r) else None
            b = r[year_ago] if year_ago < len(r) else None
            if not isinstance(a, (int, float)) or not row_name or len(raw) > 140:
                continue
            if number_ == 1:
                key = key_statement1(priority, row_name)
            else:
                key = key_statement2(row_name, parent)
                if code.count('.') == 1 and not row_name.startswith('industr'):
                    parent = key
            if key is None:
                unknown.append(raw[:60])
                continue
            if key in seen:
                raise ValueError(f'two rows read as "{key}": {raw[:60]}')
            seen.add(key)
            b = float(b) if isinstance(b, (int, float)) and b else None
            published = None
            if b:
                growth = a / b - 1
                for p in r[current + 1:]:  # RBI's own percentage columns, to confirm the columns used
                    if isinstance(p, (int, float)):
                        for q in (p / 100, p):
                            if published is None or abs(q - growth) < abs(published - growth):
                                published = q
            out.append(dict(id=('I:' if number_ == 1 else 'II:') + key, level=a / 100, base=b / 100 if b else None,
                            published=published, date=today, base_date=cols[year_ago], source=name))
        months.append((today.year, today.month))
    wb.close()
    if months[0] != months[1]:
        raise ValueError('the two statements are for different months')
    if unknown:
        raise ValueError(f'rows not recognised (RBI may have added or renamed them): {unknown[:5]}')
    missing = [k for k in ESSENTIAL if k not in {r['id'] for r in out}]
    if missing:
        raise ValueError(f'main rows missing: {missing}')
    y, m = months[0]
    return dict(month=dt.date(y, m, calendar.monthrange(y, m)[1]), rows=out)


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


def wait(xl):
    for _ in range(180):
        try:
            if xl.CalculationState == 0:
                return
        except Exception:
            pass
        time.sleep(1)


def calculate(xl):
    """Recalculate once and wait: Excel refuses further calls while it is still busy."""
    for _ in range(60):
        try:
            xl.CalculateFull()
            break
        except Exception:
            time.sleep(1)
    wait(xl)


def history_against_files(wb, files, history_end):
    """List where growth carried from the old workbook differs from the month's own RBI file (last 13 months)."""
    table = wb.Worksheets('Growth').Range('GridTable').Value2
    months = table[0][4:]
    names = {r[2]: r[1] for r in table[2:] if r[2]}
    out = []
    recent = sorted(m for m in files if serial(m) <= history_end + 0.5)[-13:]
    for month in recent:
        col = 4 + months.index(serial(month))
        shown = {r[2]: r[col] for r in table[2:] if r[2]}
        for row in files[month]['rows']:
            old = shown.get(row['id'])
            if row['base'] and isinstance(old, float):
                own = row['level'] / row['base'] - 1
                if abs(own - old) > 0.0015:
                    out.append((serial(month), names[row['id']], old, own, (old - own) * 100, row['source']))
    return out


def fill(wb, files, note):
    xl = wb.Application
    before = wb.Worksheets('Growth').Range('GridTable').Value2
    xl.Calculation = -4135  # manual while writing, so Excel is not recalculating between our calls
    rows = []
    for month in sorted(files):
        for r in files[month]['rows']:
            rows.append((serial(month), r['id'], r['level'], r['base'], r['published'], serial(r['date']),
                         serial(r['base_date']), r['source']))
    ws = wb.Worksheets('D_Obs')
    ws.Range('A4:H12000').ClearContents()
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + len(rows), 8)).Value2 = tuple(rows)
    wb.Worksheets('Control').Range('SourceNote').Value = note
    wb.Worksheets('Control').Range('RefreshedOn').Value2 = serial(dt.date.today())
    calculate(xl)
    after = wb.Worksheets('Growth').Range('GridTable').Value2
    changes = []
    for old_row, new_row in zip(before[2:], after[2:]):
        for month, a, b in zip(before[0][4:], old_row[4:], new_row[4:]):
            if isinstance(a, float) and (not isinstance(b, float) or abs(a - b) > 0.0005):
                changes.append((month, old_row[1], a, b if isinstance(b, float) else 'removed'))
    log = wb.Worksheets('Change Log')
    log.Range('A4:D5000').ClearContents()
    log.Range('A2').Value = f'Last refresh {dt.datetime.now():%d-%b-%Y %H:%M}: {len(changes)} earlier growth figures changed.'
    if changes:
        block = tuple(changes[:4000])
        log.Range(log.Cells(4, 1), log.Cells(3 + len(block), 4)).Value2 = block
    history_end = wb.Worksheets('Control').Range('HistEnd').Value2
    differences = history_against_files(wb, files, history_end)
    page = wb.Worksheets('History vs Files')
    page.Range('A5:F2000').ClearContents()
    if differences:
        block = tuple(differences[:1900])
        page.Range(page.Cells(5, 1), page.Cells(4 + len(block), 6)).Value2 = block
    calculate(xl)
    xl.Calculation = -4105  # back to automatic before saving
    wait(xl)
    return len(rows), changes


def summary(wb):
    return [tuple(r[:4]) for r in wb.Worksheets('Checks').Range('CheckTable').Value2 if r[0]]


def update_workbook(files, note, workbook):
    import win32com.client as w32
    xl = w32.DispatchEx('Excel.Application')
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(os.path.abspath(workbook), UpdateLinks=0)
        if wb.ReadOnly:
            fail('the workbook is open elsewhere. Close it in Excel and run again.')
        wait(xl)
        _, changes = fill(wb, files, note)
        checks = summary(wb)
        wb.Worksheets('Control').Activate()
        wb.Save()
        return changes, checks
    finally:
        xl.Quit()  # alerts are off, so anything unsaved is discarded


def file_copy(path, item):
    day = max(r['date'] for r in item['rows'])
    stem = f'{day:%Y-%m-%d} Sectoral Credit'
    target, n = os.path.join(SOURCES, stem + '.xlsx'), 1
    while os.path.exists(target):
        if open(target, 'rb').read() == open(path, 'rb').read():
            return target
        n += 1
        target = os.path.join(SOURCES, f'{stem} (version {n}).xlsx')
    shutil.copyfile(path, target)
    return target


def note_for(files):
    return f'{len(files)} monthly files, latest {max(files):%b-%Y}'


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('rbi_files', nargs='*', help='new RBI files; default: those in the Inbox folder')
    ap.add_argument('--workbook', default=WORKBOOK)
    args = ap.parse_args()

    new = [os.path.abspath(p) for p in args.rbi_files]
    inbox = []
    if not new and os.path.isdir(INBOX):
        inbox = [os.path.join(INBOX, f) for f in sorted(os.listdir(INBOX))
                 if f.lower().endswith('.xlsx') and not f.startswith('~') and is_sectoral(os.path.join(INBOX, f))]
        new = inbox
    for p in new:
        if not os.path.isfile(p):
            fail(f'file not found: {p}')
    parsed = {p: read(p) for p in new}  # read all new files before filing any of them
    filed = [file_copy(p, item) for p, item in parsed.items()]
    files = latest_per_month()
    import pywintypes
    for attempt in (1, 2, 3, 4):
        try:
            changes, checks = update_workbook(files, note_for(files), args.workbook)
            break
        except (pywintypes.com_error, AttributeError):  # Excel busy: nothing saved, start again
            if attempt == 4:
                raise
            time.sleep(10)
    for p in inbox:
        os.remove(p)  # the filed copy now holds it

    print(f'Refreshed from {note_for(files)}.')
    for p in filed:
        print(' added:', os.path.basename(p))
    print(f'Earlier growth figures changed: {len(changes)} (see the Change Log tab).')
    for item, found, expected, status in checks:
        print(f'  {status:6} {item}: {label(found)}' + (f' (expected {label(expected)})' if expected not in (None, '') else ''))


if __name__ == '__main__':
    sys.exit(main())
