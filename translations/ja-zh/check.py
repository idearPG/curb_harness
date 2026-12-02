# -*- coding: utf-8 -*-
"""Validate the generated markdown sample."""
import re
import sys

P = 'テーブル定義書_サンプル.md'
t = open(P, encoding='utf-8').read()
lines = t.split('\n')
print('lines', len(lines), 'chars', len(t), 'ellipsis', t.count('…'))
print('fences', t.count('```'), 'sql fences', t.count('```sql'))


def sect(a, b):
    i = [k for k, l in enumerate(lines) if l.startswith(a)][0]
    j = [k for k, l in enumerate(lines) if k > i and l.startswith(b)][0]
    return i, j


for a in ('### 1.2', '### 2.2'):
    i, j = sect(a, '### ')
    rows = [l for l in lines[i:j] if re.match(r'^\| \d+ \|', l)]
    bad = [l for l in rows if l.count('|') != 11]
    print(a, 'rows', len(rows), 'bad_cols', len(bad))
    for l in bad[:3]:
        print('   BAD:', l[:180])

# every pipe-table block must have consistent column count
blocks, cur = [], []
for i, l in enumerate(lines):
    if l.startswith('|'):
        cur.append((i + 1, l))
    elif cur:
        blocks.append(cur)
        cur = []
if cur:
    blocks.append(cur)
for b in blocks:
    counts = {l.count('|') for _, l in b}
    if len(counts) > 1:
        print('inconsistent table at line', b[0][0], counts, 'rows', len(b))
        for n, l in b:
            if l.count('|') != max(set(x.count('|') for _, x in b), key=[x[1].count('|') for x in b].count):
                print('   line', n, l[:160])
print('tables', len(blocks))

# japanese leftovers in logical-name column of field tables
for a in ('### 1.2', '### 2.2'):
    i, j = sect(a, '### ')
    bad = []
    for l in lines[i:j]:
        if re.match(r'^\| \d+ \|', l):
            cell = l.split('|')[3]
            if re.search(r'[\u3040-\u30ff]', cell):
                bad.append(cell.strip())
    print(a, 'rows still containing kana:', len(bad))
    for c in bad[:8]:
        print('   ', c)