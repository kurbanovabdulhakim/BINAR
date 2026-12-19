from pathlib import Path
import openpyxl
import os
from collections import defaultdict

out_dir = str(Path(__file__).resolve().parent.parent / 'data')
os.makedirs(out_dir, exist_ok=True)

wb = openpyxl.load_workbook(str(Path(__file__).resolve().parent.parent / 'data' / 'account.xlsx'), data_only=True)
s1 = wb['Sheet1']
s2 = wb['Sheet2']

# Also check total sums in Sheet1 and Sheet2!
s1_total = 0.0
s1_info = defaultdict(lambda: {'count': 0, 'units': set(), 'prices': set(), 'qty_sum': 0.0, 'total_sum': 0.0})
for r in range(2, s1.max_row+1):
    name = s1.cell(r, 1).value
    if name is None:
        continue
    name_s = str(name)
    unit = str(s1.cell(r, 3).value or '')
    qty = s1.cell(r, 4).value or 0
    price = s1.cell(r, 5).value or 0
    tot = s1.cell(r, 6).value or 0
    try: qty = float(qty)
    except: qty = 0
    try: price = float(price)
    except: price = 0
    try: tot = float(tot)
    except: tot = 0
    s1_total += tot
    d = s1_info[name_s]
    d['count'] += 1
    d['units'].add(unit)
    d['prices'].add(round(price, 2))
    d['qty_sum'] += qty
    d['total_sum'] += tot

with open(os.path.join(out_dir, 'sheet1_unique.txt'), 'w', encoding='utf-8') as f:
    for name in sorted(s1_info.keys()):
        d = s1_info[name]
        p_sample = sorted(d['prices'])[:5]
        cnt = d['count']
        units = sorted(d['units'])
        qty_s = d['qty_sum']
        tot_s = d['total_sum']
        f.write(f'{cnt:3d} | {name!r} | units={units} | qty={qty_s:.2f} | tot={tot_s:,.2f} | p={p_sample}\n')

s2_total = 0.0
s2_info = defaultdict(lambda: {'count': 0, 'units': set(), 'prices': set(), 'qty_sum': 0.0, 'total_sum': 0.0})
for r in range(2, s2.max_row+1):
    name = s2.cell(r, 8).value
    if name is None:
        continue
    name_s = str(name)
    unit = str(s2.cell(r, 10).value or '')
    qty = s2.cell(r, 11).value or 0
    price = s2.cell(r, 12).value or 0
    tot = s2.cell(r, 14).value or 0
    try: qty = float(qty)
    except: qty = 0
    try: price = float(price)
    except: price = 0
    try: tot = float(tot)
    except: tot = 0
    s2_total += tot
    d = s2_info[name_s]
    d['count'] += 1
    d['units'].add(unit)
    d['prices'].add(round(price, 2))
    d['qty_sum'] += qty
    d['total_sum'] += tot

with open(os.path.join(out_dir, 'sheet2_unique.txt'), 'w', encoding='utf-8') as f:
    for name in sorted(s2_info.keys()):
        d = s2_info[name]
        p_sample = sorted(d['prices'])[:5]
        cnt = d['count']
        units = sorted(d['units'])
        qty_s = d['qty_sum']
        tot_s = d['total_sum']
        f.write(f'{cnt:3d} | {name!r} | units={units} | qty={qty_s:.2f} | tot={tot_s:,.2f} | p={p_sample}\n')

# Also check date overlaps
s1_months = defaultdict(int)
s1_month_tot = defaultdict(float)
for r in range(2, s1.max_row+1):
    if s1.cell(r, 1).value is None: continue
    dt = s1.cell(r, 8).value
    m = str(dt)[:7] if dt else 'None'
    try: tot = float(s1.cell(r, 6).value or 0)
    except: tot = 0
    s1_months[m] += 1
    s1_month_tot[m] += tot

s2_months = defaultdict(int)
s2_month_tot = defaultdict(float)
for r in range(2, s2.max_row+1):
    if s2.cell(r, 8).value is None: continue
    m = str(s2.cell(r, 4).value or 'None')
    try: tot = float(s2.cell(r, 14).value or 0)
    except: tot = 0
    s2_months[m] += 1
    s2_month_tot[m] += tot

print(f'Sheet1: {len(s1_info)} unique, total={s1_total:,.2f}')
for m in sorted(s1_months):
    print(f'  S1 {m}: {s1_months[m]:4d} rows, sum={s1_month_tot[m]:,.2f}')

print(f'\nSheet2: {len(s2_info)} unique, total={s2_total:,.2f}')
for m in sorted(s2_months):
    print(f'  S2 {m}: {s2_months[m]:4d} rows, sum={s2_month_tot[m]:,.2f}')

# Check if there are any non-empty rows at the bottom of Sheet1 or Sheet2
print('\nLast 3 non-empty rows Sheet1:')
for r in range(s1.max_row, 0, -1):
    if any(s1.cell(r, c).value is not None for c in range(1, 10)):
        print(f'  row {r}: {[s1.cell(r, c).value for c in range(1, 10)]}')
        break
print('Last 3 non-empty rows Sheet2:')
for r in range(s2.max_row, 0, -1):
    if any(s2.cell(r, c).value is not None for c in range(1, 24)):
        print(f'  row {r}: {[s2.cell(r, c).value for c in range(1, 15)]}')
        break
