import re, json, sys, os

def to_num(tok):
    tok = tok.strip()
    if tok in ('', '-', '–', '—'):
        return 0.0
    neg = False
    if tok.startswith('(') and tok.endswith(')'):
        neg = True
        tok = tok[1:-1]
    tok = tok.replace(',', '').replace('₹','').strip()
    tok = tok.rstrip('*')
    try:
        v = float(tok)
    except ValueError:
        return None
    return -v if neg else v

NUM_RE = re.compile(r'^-?\(?[\d,]+(\.\d+)?\)?\*?$|^-$|^–$')

def is_number_token(tok):
    tok = tok.strip()
    if tok == '':
        return False
    return bool(NUM_RE.match(tok))

def parse_page(page_text, target_year=None):
    """Return (form_title, {label: [numbers...]}) for the 'year ended {target_year}' block on this page.
    If target_year is given, prefer the block whose 'year ended' line mentions that year (handles pages
    that show both current-year and prior-year 'year ended' blocks, e.g. FY2024's compact 2-year layout).
    Falls back to the LAST 'year ended' occurrence if no year-specific match is found."""
    lines = page_text.split('\n')
    title_line = lines[0].strip() if lines else ''
    if title_line.startswith('FORM L-2-A-PL'):
        # Single combined table (current+prior columns side by side) - no block slicing needed.
        return _parse_block(lines, title_line)
    year_start = None
    if target_year:
        for i, l in enumerate(lines):
            if 'year ended' in l.lower() and str(target_year) in l:
                year_start = i
                break
    if year_start is None:
        for i, l in enumerate(lines):
            if 'year ended' in l.lower():
                year_start = i
    if year_start is None:
        for i, l in enumerate(lines):
            if 'balance sheet' in l.lower():
                year_start = i
                break
    if year_start is None:
        return title_line, {}
    # find next marker after year_start (another 'quarter ended' or 'year ended' or end)
    year_end = len(lines)
    for i in range(year_start+1, len(lines)):
        if 'quarter ended' in lines[i].lower() or ('year ended' in lines[i].lower()):
            year_end = i
            break
    block = lines[year_start:year_end]
    return _parse_block(block, title_line)


def _parse_block(block, title_line):
    result = {}
    pending_label = None
    pending_nums = None

    def emit(label, nums):
        key = label
        n = 2
        while key in result:
            key = f'{label} ({n})'
            n += 1
        result[key] = nums

    for raw in block:
        if not raw.strip():
            continue
        parts = [p.strip() for p in raw.split('|')]
        parts = [p for p in parts if p != '']
        if not parts:
            continue
        # separate leading non-numeric tokens (label) from numeric tokens
        label_tokens = []
        num_tokens = []
        started_nums = False
        for p in parts:
            if is_number_token(p):
                started_nums = True
                num_tokens.append(p)
            else:
                if not started_nums:
                    label_tokens.append(p)
        label = ' '.join(label_tokens).strip()
        nums = [to_num(t) for t in num_tokens]
        if label and nums:
            emit(label, nums)
            pending_label = None
            pending_nums = None
        elif label and not nums:
            if pending_nums is not None:
                emit(label, pending_nums)
                pending_nums = None
            else:
                pending_label = label
        elif nums and not label:
            if pending_label is not None:
                emit(pending_label, nums)
                pending_label = None
            else:
                pending_nums = nums
    return title_line, result

def parse_file(path, target_year=None):
    with open(path, encoding='utf-8') as f:
        content = f.read()
    pages = re.split(r'=====PAGE (\d+)=====\n', content)[1:]
    out = {}
    for i in range(0, len(pages), 2):
        pnum = pages[i]
        ptext = pages[i+1]
        title, data = parse_page(ptext, target_year=target_year)
        if data:
            out[f'page{pnum}_{title[:60]}'] = data
    return out

if __name__ == '__main__':
    indir = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\Public Disclosures\raw'
    outdir = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\Public Disclosures\parsed'
    os.makedirs(outdir, exist_ok=True)
    for fname in sorted(os.listdir(indir)):
        if not fname.endswith('.txt'):
            continue
        fy = fname.split('_')[0]
        target_year = fy.replace('FY', '')
        data = parse_file(os.path.join(indir, fname), target_year=target_year)
        outpath = os.path.join(outdir, fy + '.json')
        with open(outpath, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=1, ensure_ascii=False)
        print(fy, '-> pages parsed:', len(data))
