"""Compose build_idfc_first_model.py from the AU builder plus the line-range replacements in idfc_fragments.py.txt."""
import re

base = open(r"D:\AI Work\_Tools\build_au_sfb_model_equitas_layout.py", encoding='utf-8').read().split('\n')
frag = open(r"D:\AI Work\_Tools\idfc_fragments.py.txt", encoding='utf-8').read().rstrip('\n').split('\n')
blocks, cur = [], None
for ln in frag:
    m = re.match(r'#@ (\d+) (\d+)$', ln)
    if m:
        cur = (int(m[1]), int(m[2]), []); blocks.append(cur)
    else:
        cur[2].append(ln)
for (a, b, _), (c, _d, _e) in zip(blocks, blocks[1:]):
    assert b < c, (a, b, c)
for a, b, new in reversed(blocks):
    base[a - 1:b] = new
src = '\n'.join(base)
compile(src, 'build_idfc_first_model.py', 'exec')
open(r"D:\AI Work\_Tools\build_idfc_first_model.py", 'w', encoding='utf-8').write(src)
print('composed', len(base), 'lines,', len(blocks), 'blocks')
