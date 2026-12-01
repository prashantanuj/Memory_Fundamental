"""One-click monthly NBFC update (started by 'Update NBFC.bat' in the folder above).

1. Finds new RBI files in the Downloads folder (or already in the Inbox):
   the NBFC statement, and the bank 'Sectoral Deployment' file used for the comparison.
2. Copies them to the Inbox (the originals stay in Downloads) and runs the refresh scripts.
3. Creates the new month's report from the latest one, or updates the charts of the same month's report.
The report's title and text are NOT written here.
"""
import argparse
import datetime as dt
import glob
import os
import re
import shutil
import subprocess
import sys
import time

sys.dont_write_bytecode = True
import refresh_nbfc as N
import refresh_sectoral as S
from refresh_rates import INBOX, ROOT

TOOLS = os.path.join(ROOT, '4 Tools')
DOWNLOADS = os.path.join(os.path.expanduser('~'), 'Downloads')
REPORTS = os.path.join(ROOT, '3 Monthly Reports')
DRAFTS = os.path.join(REPORTS, 'Drafts and Unreleased')
MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October',
               'November', 'December']
DECK = re.compile(r'^Monthly NBFC Trend (' + '|'.join(MONTH_NAMES) + r') (\d{4})\.pptx$', re.I)


class Stop(Exception):
    pass


def is_open(path):
    """True if Excel has the workbook open."""
    try:
        with open(path, 'r+b'):
            return False
    except PermissionError:
        return True


def kind_and_month(path):
    """('nbfc' or 'bank', data month-end) for an RBI file this routine handles, else None."""
    if N.is_nbfc(path):
        try:
            return 'nbfc', N.read_file(path)['month']
        except Exception as e:
            raise Stop(f'{os.path.basename(path)} looks like an NBFC statement but cannot be read: {e}')
    if S.is_sectoral(path):
        try:
            return 'bank', S.read_file(path)['month']
        except Exception as e:
            print(f'  skipped {os.path.basename(path)}: it cannot be read as a bank sectoral file ({e})')
    return None


def saved_months(folder, suffix):
    out = set()
    for p in glob.glob(os.path.join(folder, '*.xlsx')):
        hit = re.match(r'(\d{4})-(\d{2})-(\d{2}) ' + suffix, os.path.basename(p))
        if hit:
            out.add(dt.date(*map(int, hit.groups())))
    return out


def new_downloads():
    """The newest download for each month not yet saved: {(kind, month): path}."""
    have = {'nbfc': saved_months(N.SOURCES, 'NBFC Credit'), 'bank': saved_months(S.SOURCES, 'Sectoral Credit')}
    cutoff = time.time() - 150 * 86400
    recent = [p for p in glob.glob(os.path.join(DOWNLOADS, '*.xlsx'))
              if not os.path.basename(p).startswith('~') and os.path.getmtime(p) > cutoff]
    found = {}
    for path in sorted(recent, key=os.path.getmtime):  # a later download of the same month wins
        hit = kind_and_month(path)
        if not hit:
            continue
        kind, month = hit
        # months already saved are left alone; very old bank files lying in Downloads are not pulled in
        if month in have[kind] or (kind == 'bank' and have[kind] and month < max(have[kind])):
            continue
        found[(kind, month)] = path
    return found


def inbox_files():
    found = {}
    for path in sorted(glob.glob(os.path.join(INBOX, '*.xlsx'))):
        if os.path.basename(path).startswith('~'):
            continue
        hit = kind_and_month(path)
        if hit:
            found[hit] = path
    return found


def run(script, *args):
    print(f'\nRunning {script} ...', flush=True)
    result = subprocess.run([sys.executable, os.path.join(TOOLS, script), *args], cwd=TOOLS)
    if result.returncode != 0:
        raise Stop(f'{script} did not finish. Read the message above.')


def deck_plan(data_month):
    """(deck, deck to copy from or None), or None if that report is already released.

    The report is named two months after the data month.
    """
    y, m = data_month.year + (data_month.month + 1) // 12, (data_month.month + 1) % 12 + 1
    name = f'Monthly NBFC Trend {MONTH_NAMES[m - 1]} {y}.pptx'
    older = []
    for folder in ('Drafts and Unreleased', 'Released'):
        for p in glob.glob(os.path.join(REPORTS, folder, '*.pptx')):
            hit = DECK.match(os.path.basename(p))
            if hit:
                when = (int(hit.group(2)), MONTH_NAMES.index(hit.group(1).capitalize()) + 1)
                if os.path.basename(p).lower() == name.lower():
                    return None if folder == 'Released' else (p, None)  # never touch a released report
                if when < (y, m):
                    older.append((when, p))
    if not older:
        raise Stop('no earlier NBFC report found to copy from')
    return os.path.join(DRAFTS, name), max(older)[1]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--check', action='store_true', help='only say what would be done')
    args = ap.parse_args()

    print('Looking for new RBI files in Downloads and the Inbox ...')
    downloads, waiting = new_downloads(), inbox_files()
    todo = {**downloads, **waiting}
    latest = max(saved_months(N.SOURCES, 'NBFC Credit'), default=None)
    unfinished = deck_plan(latest) if latest and not todo else None
    if unfinished and unfinished[1]:  # an earlier run saved the data but did not get as far as the report
        print(f'  The report for the latest data is missing: {os.path.basename(unfinished[0])}')
        if args.check:
            print('\nCheck only: nothing was changed.')
            return 0
        run('refresh_nbfc.py')
        run('update_nbfc_deck.py', unfinished[0], '--from', unfinished[1])
        print('\nDONE. Ask Claude to rewrite the title and text before you send the report.')
        return 0
    if not todo:
        print('\nNothing new to do.' + (f' The latest NBFC month already saved is {latest:%B %Y}.' if latest else ''))
        print('Download the new month\'s Excel "Statement" from RBI, then run this again:')
        print('  https://www.rbi.org.in/scripts/Data_Sectoral_Deployment_NBFC.aspx')
        return 0
    for (kind, month), path in sorted(todo.items(), key=lambda x: (x[0][1], x[0][0])):
        where = 'Inbox' if (kind, month) in waiting else 'Downloads'
        print(f'  {"NBFC statement" if kind == "nbfc" else "Bank sectoral file"} for {month:%B %Y}: '
              f'{os.path.basename(path)} (in {where})')
    nbfc_months = [month for kind, month in todo if kind == 'nbfc']
    has_bank = any(kind == 'bank' for kind, _ in todo)
    latest = max(list(saved_months(N.SOURCES, 'NBFC Credit')) + nbfc_months, default=None)
    deck = deck_plan(latest) if nbfc_months else None
    if deck:
        print(f'  Report: {os.path.basename(deck[0])} '
              + (f'(new, copied from {os.path.basename(deck[1])})' if deck[1] else '(charts updated)'))
    if args.check:
        print('\nCheck only: nothing was changed.')
        return 0

    for book in (N.BANK_BOOK, N.WORKBOOK):
        if os.path.exists(book) and is_open(book):
            raise Stop(f'please close "{os.path.basename(book)}" in Excel, then run this again.')
    os.makedirs(INBOX, exist_ok=True)
    for key, path in downloads.items():
        if key not in waiting:
            target = os.path.join(INBOX, os.path.basename(path))
            if os.path.exists(target):
                target = os.path.join(INBOX, f'{key[0]} {key[1]:%Y-%m} {os.path.basename(path)}')
            shutil.copyfile(path, target)

    if has_bank:
        run('refresh_sectoral.py')
    run('refresh_nbfc.py')
    if deck:
        run('update_nbfc_deck.py', deck[0], *(['--from', deck[1]] if deck[1] else []))

    print('\n' + '=' * 70)
    print('DONE.')
    if deck:
        print(f'Report: {deck[0]}')
        if deck[1]:
            print("Its title, date, summary text, Outlook and disclaimer date are still last month's.")
        else:
            print('Its charts are updated; read the summary text against the new figures.')
        print('Ask Claude to rewrite the text before you send it.')
    else:
        print('The workbooks are updated. There was no new NBFC statement, so the report was not changed.')
    return 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except Stop as e:
        print(f'\nSTOPPED: {e}')
        sys.exit(1)
