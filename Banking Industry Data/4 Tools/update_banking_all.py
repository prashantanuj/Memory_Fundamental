"""One-click monthly banking update (started by 'Update Banking.bat' in the folder above).

1. Finds new RBI files in the Downloads folder (or already in the Inbox):
   the lending and deposit rates Excel file, the bank 'Sectoral Deployment' Excel file and the
   'Scheduled Banks' Statement of Position' PDF.
2. Copies them to the Inbox (the originals stay in Downloads) and runs the matching refresh scripts.
3. Creates the month's report once the rates file and the sectoral file for the same month are both in.
   The report is never changed after it has been moved to 'Released'.
The report's title and text are NOT written here.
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
import pymupdf

sys.dont_write_bytecode = True
import refresh_fortnightly as F
import refresh_rates as R
import refresh_sectoral as S
from refresh_nbfc import is_nbfc
from update_nbfc_all import MONTH_NAMES, Stop, is_open, run

ROOT, INBOX = R.ROOT, R.INBOX
DOWNLOADS = os.path.join(os.path.expanduser('~'), 'Downloads')
REPORTS = os.path.join(ROOT, '3 Monthly Reports')
RATE_SOURCES = os.path.join(ROOT, '2 RBI Source Data', 'Lending and Deposit Rates')
SECTOR_SOURCES, STATEMENT_SOURCES = S.SOURCES, F.SOURCES
BOOKS = [os.path.join(ROOT, '1 Master Workbooks', n) for n in
         ('Banks MCLR (new).xlsx', 'SCB Fortnightly data (new).xlsx', 'Gross Bank Credit by Major Sectors (new).xlsx')]
DECK = re.compile(r'^Monthly Banking Trend (' + '|'.join(MONTH_NAMES) + r') (\d{4})\.pptx$', re.I)
TITLES = {'rates': 'Lending and deposit rates', 'sector': 'Bank credit by sector', 'fortnight': 'Fortnightly statement'}


def month_end(y, m):
    return dt.date(y, m, calendar.monthrange(y, m)[1])


def add_months(d, n):
    y, m = divmod(d.year * 12 + d.month - 1 + n, 12)
    return month_end(y, m + 1)


def is_statement(path):
    """True for RBI's fortnightly statement PDF (judged by the heading on page 1)."""
    try:
        with pymupdf.open(path) as doc:
            head = ' '.join(doc[0].get_text().split())
    except Exception:
        return False
    return bool(re.search(r'Scheduled Banks.{0,3} Statement of Position in India', head[:400], re.I)
                and 'SCHEDULED COMMERCIAL BANKS' in head.upper())


def has_rates_sheet(path):
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
    except Exception:
        return False
    found = any('mclr' in n.lower() for n in wb.sheetnames)
    wb.close()
    return found


def kind_and_date(path):
    """(kind, date) for an RBI file this routine handles, else None.

    rates: month-end of the latest MCLR month; sector: data month-end; fortnight: statement date.
    """
    name = os.path.basename(path)
    try:
        if path.lower().endswith('.pdf'):
            if not is_statement(path):
                return None
            return 'fortnight', max(r['release'] for r in F.read_pdf(path))
        if is_nbfc(path):
            return None  # 'Update NBFC' handles these
        if has_rates_sheet(path):
            latest = max(R.parse(path)['D_MCLR_Bank'][0][3:])
            return 'rates', month_end(latest.year, latest.month)
        if S.is_sectoral(path):
            return 'sector', S.read_file(path)['month']
    except (Exception, SystemExit) as e:  # e.g. one of your own workbooks with a similar tab name
        why = str(e).replace('STOPPED: ', '')
        print(f'  note: skipped {name}: it looks like an RBI file but cannot be read ({why})')
    return None


def saved(folder, pattern):
    """Dates of the saved source files whose names match the pattern (year, month[, day])."""
    out = set()
    for name in os.listdir(folder) if os.path.isdir(folder) else []:
        hit = re.match(pattern, name)
        if hit:
            parts = [int(x) for x in hit.groups()]
            out.add(dt.date(*parts) if len(parts) == 3 else month_end(*parts))
    return out


def saved_state():
    return {'rates': saved(RATE_SOURCES, r'(\d{4})-(\d{2}) Lending'),
            'sector': saved(SECTOR_SOURCES, r'(\d{4})-(\d{2})-(\d{2}) Sectoral Credit'),
            # official PDFs only: a PDF for a date held as a website copy is still worth adding
            'fortnight': saved(STATEMENT_SOURCES, r'(\d{4})-(\d{2})-(\d{2}) SCB Statement.*\.pdf$')}


def recent_downloads():
    cutoff = time.time() - 150 * 86400
    files = [p for ext in ('*.xlsx', '*.pdf') for p in glob.glob(os.path.join(DOWNLOADS, ext))
             if not os.path.basename(p).startswith('~') and os.path.getmtime(p) > cutoff]
    return sorted(files, key=os.path.getmtime)  # a later download of the same period wins


def new_files(have):
    """(from downloads, waiting in the Inbox), each {(kind, date): path}."""
    downloads, waiting = {}, {}
    for path in recent_downloads():
        hit = kind_and_date(path)
        if not hit:
            continue
        kind, date = hit
        if date in have[kind]:
            continue
        # rates and sectoral files replace history, so an older one is never pulled in
        if kind != 'fortnight' and have[kind] and date < max(have[kind]):
            continue
        downloads[hit] = path
    for path in sorted(glob.glob(os.path.join(INBOX, '*.xlsx')) + glob.glob(os.path.join(INBOX, '*.pdf'))):
        if os.path.basename(path).startswith('~'):
            continue
        hit = kind_and_date(path)
        if not hit:
            continue
        kind, date = hit
        if kind == 'rates' and have[kind] and date < max(have[kind]):
            print(f'  note: {os.path.basename(path)} in the Inbox is older than the rates already loaded; left there')
            continue
        waiting[hit] = path
    newest_rates = max((d for k, d in list(downloads) + list(waiting) if k == 'rates'), default=None)
    for group in (downloads, waiting):  # the rates file carries the full history: only the newest is needed
        for key in [k for k in group if k[0] == 'rates' and k[1] != newest_rates]:
            del group[key]
    return downloads, waiting


def report_month(state):
    """The data month a report can be made for: sectoral credit and lending rates both in. Else (None, why)."""
    if not state['rates'] or not state['sector']:
        return None, 'the rates file or the sectoral file is missing'
    sector, rates = max(state['sector']), add_months(max(state['rates']), -1)  # rates lag MCLR by a month
    if sector == rates:
        return sector, None
    if sector > rates:
        return None, f"RBI's lending and deposit rates file with data for {sector:%B %Y} is still to come"
    return None, f"RBI's bank credit by sector file for {rates:%B %Y} is still to come"


def deck_plan(data_month):
    """(deck, deck to copy from or None), or None if that report is already released.

    The report is named two months after the data month.
    """
    target = add_months(data_month, 2)
    name = f'Monthly Banking Trend {MONTH_NAMES[target.month - 1]} {target.year}.pptx'
    released = os.path.join(REPORTS, 'Released', name)
    draft = os.path.join(REPORTS, 'Drafts and Unreleased', name)
    if os.path.exists(released):
        return None
    if os.path.exists(draft):
        return draft, None
    older = []
    for folder in ('Drafts and Unreleased', 'Released'):
        for path in glob.glob(os.path.join(REPORTS, folder, '*.pptx')):
            hit = DECK.match(os.path.basename(path))
            if hit:
                when = month_end(int(hit.group(2)), MONTH_NAMES.index(hit.group(1).capitalize()) + 1)
                if when < target:
                    older.append((when, path))
    if not older:
        raise Stop('no earlier banking report found to copy from')
    return draft, max(older)[1]


def yes(question):
    try:
        return input(question + ' Type y and press Enter for yes, or just press Enter for no: ').strip().lower() == 'y'
    except EOFError:
        return False


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--check', action='store_true', help='only say what would be done')
    args = ap.parse_args()

    print('Looking for new RBI files in Downloads and the Inbox (this can take a minute) ...', flush=True)
    have = saved_state()
    downloads, waiting = new_files(have)
    todo = {**downloads, **waiting}
    for (kind, date), path in sorted(todo.items(), key=lambda x: (x[0][0], x[0][1])):
        when = f'{date:%d %B %Y}' if kind == 'fortnight' else f'{date:%B %Y}'
        where = 'Inbox' if (kind, date) in waiting else 'Downloads'
        print(f'  {TITLES[kind]} ({when}): {os.path.basename(path)} (in {where})')
    if not todo:
        print('  No new RBI file found.')

    after = {kind: dates | {d for k, d in todo if k == kind} for kind, dates in have.items()}
    month, why = report_month(after)
    plan = deck_plan(month) if month else None
    new_for_report = bool(month) and any((k == 'sector' and d == month) or (k == 'rates' and d == add_months(month, 1))
                                         for k, d in todo)
    create = bool(plan and plan[1])
    update = bool(plan and not plan[1] and new_for_report)
    ask = bool(plan and not plan[1] and not new_for_report and any(k == 'fortnight' for k, _ in todo))
    if month is None:
        print(f'  Report: waiting, because {why}.')
    elif plan is None:
        print('  Report: the one for this month is already in Released; it will not be changed.')
    elif create:
        print(f'  Report: {os.path.basename(plan[0])} will be created from {os.path.basename(plan[1])}')
    elif update:
        print(f'  Report: charts of {os.path.basename(plan[0])} will be updated')
    elif ask:
        print(f'  Report: {os.path.basename(plan[0])} exists; you will be asked before its charts are changed')
    else:
        print(f'  Report: {os.path.basename(plan[0])} already exists; no change to it.')

    if args.check:
        print('\nCheck only: nothing was changed.')
        return 0
    if not todo and not create:
        print('\nNothing new to do.')
        print('Download the new files from https://www.rbi.org.in (rates and bank credit by sector as Excel,')
        print('the fortnightly statement as PDF), leave them in Downloads and run this again.')
        return 0

    for book in BOOKS:
        if os.path.exists(book) and is_open(book):
            raise Stop(f'please close "{os.path.basename(book)}" in Excel, then run this again.')
    os.makedirs(INBOX, exist_ok=True)
    placed = dict(waiting)
    for key, path in downloads.items():
        if key not in placed:
            target = os.path.join(INBOX, os.path.basename(path))
            if os.path.exists(target):
                target = os.path.join(INBOX, f'{key[0]} {key[1]:%Y-%m-%d} {os.path.basename(path)}')
            shutil.copyfile(path, target)
            placed[key] = target

    kinds = {k for k, _ in todo}
    if 'rates' in kinds:
        run('refresh_rates.py', next(p for (k, _), p in placed.items() if k == 'rates'))
    if 'fortnight' in kinds:
        run('refresh_fortnightly.py')
    if 'sector' in kinds:
        run('refresh_sectoral.py')
    if ask:
        print()
        update = yes(f'Put the new fortnight into the charts of {os.path.basename(plan[0])}?')
    if create or update:
        run('update_deck_charts.py', plan[0], *(['--from', plan[1]] if plan[1] else []))

    print('\n' + '=' * 70)
    print('DONE.')
    if todo:
        print("Open each updated workbook and look at its 'Checks' tab.")
    if create:
        print(f'New report: {plan[0]}')
        print("Its title, date, summary text, policy paragraph, Outlook and disclaimer date are still last month's.")
        print('Ask Claude to rewrite the text before you send it.')
    elif update:
        print(f'Charts updated: {plan[0]}')
        print('The text was not changed. Ask Claude to check it against the new figures.')
    elif month is None:
        print(f'The report was not made yet, because {why}. Run this again when you have it.')
    else:
        print('The report was not changed.')
    return 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except Stop as e:
        print(f'\nSTOPPED: {e}')
        sys.exit(1)
