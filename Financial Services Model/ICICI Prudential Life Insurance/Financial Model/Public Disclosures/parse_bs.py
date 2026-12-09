import re, json, os
from parse_disclosures import is_number_token, to_num

def parse_bs_page(page_text):
    lines = page_text.split('\n')
    # find 'Balance Sheet' header line
    start = None
    for i, l in enumerate(lines):
        if 'balance sheet' in l.lower():
            start = i
            break
    if start is None:
        return {}
    # stop at 'Contingent Liabilities' section
    end = len(lines)
    for i in range(start+1, len(lines)):
        if 'contingent liabilities' in lines[i].lower():
            end = i
            break
    block = lines[start:end]
    result = {}
    pending_nums = None
    for raw in block:
        if not raw.strip():
            continue
        parts = [p.strip() for p in raw.split('|')]
        parts = [p for p in parts if p != '']
        if not parts:
            continue
        label_tokens = []
        num_tokens = []
        started = False
        for p in parts:
            if is_number_token(p):
                started = True
                num_tokens.append(p)
            elif not started:
                label_tokens.append(p)
        label = ' '.join(label_tokens).strip()
        nums = [to_num(t) for t in num_tokens]
        if label and nums:
            key = label
            n = 2
            while key in result:
                key = f'{label} ({n})'; n += 1
            result[key] = nums
            pending_nums = None
        elif nums and not label:
            pending_nums = nums
        elif label and not nums:
            if pending_nums is not None:
                key = label
                n = 2
                while key in result:
                    key = f'{label} ({n})'; n += 1
                result[key] = pending_nums
                pending_nums = None
            # else: header with no value ever (e.g. 'Sources Of Funds') -> skip
    return result

if __name__ == '__main__':
    indir = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\Public Disclosures\raw'
    outdir = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model\Public Disclosures\parsed'
    for fname in sorted(os.listdir(indir)):
        if not fname.endswith('.txt'):
            continue
        fy = fname.split('_')[0]
        with open(os.path.join(indir, fname), encoding='utf-8') as f:
            content = f.read()
        pages = re.split(r'=====PAGE (\d+)=====\n', content)[1:]
        bs_data = None
        for i in range(0, len(pages), 2):
            ptext = pages[i+1]
            if ptext.startswith('FORM L-3-A-BS'):
                bs_data = parse_bs_page(ptext)
                break
        outpath = os.path.join(outdir, fy + '_BS.json')
        with open(outpath, 'w', encoding='utf-8') as f:
            json.dump(bs_data or {}, f, indent=1, ensure_ascii=False)
        print(fy, 'BS rows:', len(bs_data) if bs_data else 0)
