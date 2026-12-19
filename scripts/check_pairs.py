from pathlib import Path
import openpyxl
from collections import defaultdict
import datetime

wb = openpyxl.load_workbook(str(Path(__file__).resolve().parent.parent / 'data' / 'account.xlsx'), data_only=True)
s1 = wb['Sheet1']
s2 = wb['Sheet2']

def norm_date_s1(v):
    if isinstance(v, datetime.datetime):
        return v.strftime('%Y-%m-%d')
    if v is None:
        return None
    return str(v)[:10]

def norm_date_s2(v):
    if isinstance(v, datetime.datetime):
        return v.strftime('%Y-%m-%d')
    if v is None:
        return None
    s = str(v).strip()
    if len(s) == 10 and s[2] == '.' and s[5] == '.':
        return f'{s[6:10]}-{s[3:5]}-{s[0:2]}'
    return s[:10]

# Build lookup of S2 by (date, amount_rounded) and also by amount_rounded
s1_rows = []
for r in range(2, s1.max_row+1):
    name = s1.cell(r, 1).value
    if name is None or str(name).strip() == 'Дуня буня (315)':
        continue
    dt = norm_date_s1(s1.cell(r, 8).value)
    unit = str(s1.cell(r, 3).value or '').strip()
    qty = float(s1.cell(r, 4).value or 0)
    price = float(s1.cell(r, 5).value or 0)
    tot = float(s1.cell(r, 6).value or 0)
    s1_rows.append((r, str(name).strip(), dt, unit, qty, price, tot))

s2_rows = []
for r in range(2, s2.max_row+1):
    name = s2.cell(r, 8).value
    if name is None or str(name).strip() == '1078 ta qator':
        continue
    dt = norm_date_s2(s2.cell(r, 3).value)
    unit = str(s2.cell(r, 10).value or '').strip()
    qty = float(s2.cell(r, 11).value or 0)
    price = float(s2.cell(r, 12).value or 0)
    tot = float(s2.cell(r, 14).value or 0)
    order = str(s2.cell(r, 1).value or '')
    s2_rows.append((r, str(name).strip(), dt, unit, qty, price, tot, order))

# Check exact (date, qty, round(tot)) matches and (date, round(tot)) matches
s2_by_dt_tot = defaultdict(list)
for row in s2_rows:
    s2_by_dt_tot[(row[2], round(row[6], -2))].append(row)

# Also check by exact qty and close price (regardless of date)
s2_by_qty_price = defaultdict(list)
for row in s2_rows:
    if row[4] > 0 and row[5] > 0:
        s2_by_qty_price[(round(row[4], 2), round(row[5], -1))].append(row)

# Check unique S1 names that have at least one exact match by (date, round(tot,-2)) or (qty, price)
pairs = defaultdict(int)
matched_s1_names = set()
for r, name, dt, unit, qty, price, tot in s1_rows:
    cands = s2_by_dt_tot.get((dt, round(tot, -2)), [])
    if len(cands) == 1:
        pairs[(name, cands[0][1])] += 1
        matched_s1_names.add(name)
    elif len(cands) > 1:
        # try exact qty match
        qc = [c for c in cands if abs(c[4] - qty) < 0.01]
        if len(qc) == 1:
            pairs[(name, qc[0][1])] += 1
            matched_s1_names.add(name)

print(f'Exact date+amount matched pairs: {len(pairs)} covering {len(matched_s1_names)} unique S1 names')

# Also check Sheet2 month distribution vs Sheet1
print('Sample non-trivial exact matches:')
for (n1, n2), cnt in sorted(pairs.items(), key=lambda x: -x[1])[:100]:
    if cnt >= 2:
        print(f'  {cnt:2d}x | S1: {n1!r}  <==>  S2: {n2!r}')

# Dump all exact pairs to scratch for reference
out = str(Path(__file__).resolve().parent.parent / 'data' / 'exact_pairs.txt')
with open(out, 'w', encoding='utf-8') as f:
    for (n1, n2), cnt in sorted(pairs.items()):
        f.write(f'{cnt:2d}x | {n1!r}  <==>  {n2!r}\n')
