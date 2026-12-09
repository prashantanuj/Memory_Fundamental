import json, os

BASE = r'D:\AI Work\Financial Services Model\ICICI Prudential Life Insurance\Financial Model'
PD = os.path.join(BASE, 'Public Disclosures')

with open(os.path.join(PD, 'parsed', 'consolidated.json'), encoding='utf-8') as f:
    CONSOL = json.load(f)

YEARS = ['FY2022', 'FY2023', 'FY2024', 'FY2025', 'FY2026']
YEAR_LABELS = ['FY22A', 'FY23A', 'FY24A', 'FY25A', 'FY26A']

SEGMENTS = [
    'Par Life', 'Par Pension', 'Par Health', 'Par Variable', 'Par Total',
    'NonPar Life', 'NonPar Annuity', 'NonPar Pension', 'NonPar Health', 'NonPar Variable', 'NonPar Total',
    'Linked Life', 'Linked Annuity', 'Linked Pension', 'Linked Health', 'Linked Variable', 'Linked Total',
    'Grand Total'
]

LAKH_TO_MN = 0.1  # convert Rs Lakhs (disclosure unit) to Rs Million (house unit)


def find_row(rows: dict, *substrings):
    """Case-insensitive search for a row whose label contains ALL given substrings (first match)."""
    if not substrings:
        raise ValueError('find_row requires at least one substring to match on')
    for k, v in rows.items():
        kl = k.lower()
        if all(s.lower() in kl for s in substrings):
            return v
    return None


def get_block(fy, block_name):
    entry = CONSOL[fy][block_name]
    if entry is None:
        return {}
    return entry['rows']


def seg_values_mn(fy, block_name, *label_substrings):
    """Return the 18-element segment array (in Rs mn) for a row in the given block/year, or None."""
    rows = get_block(fy, block_name)
    v = find_row(rows, *label_substrings)
    if v is None:
        return None
    return [x * LAKH_TO_MN for x in v]
