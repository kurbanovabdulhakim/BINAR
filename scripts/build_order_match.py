import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import defaultdict
import datetime

from pathlib import Path
BASE_DIR = Path(__file__).resolve().parent.parent
PATH = str(BASE_DIR / 'data' / 'account.xlsx')

def parse_date_s1(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if v is None:
        return None
    try:
        return datetime.date.fromisoformat(str(v).strip()[:10])
    except Exception:
        return None

def parse_date_s2(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if v is None:
        return None
    s = str(v).strip()
    if len(s) == 10 and s[2] == '.' and s[5] == '.':
        try:
            return datetime.date(int(s[6:10]), int(s[3:5]), int(s[0:2]))
        except Exception:
            return None
    try:
        return datetime.date.fromisoformat(s[:10])
    except Exception:
        return None

def to_float(v):
    if isinstance(v, (int, float)):
        return float(v)
    return 0.0

def main():
    wb = openpyxl.load_workbook(PATH)
    s1 = wb['Sheet1']
    s2 = wb['Sheet2']

    # 1. Load Sheet1 rows (Mar 1 - Nov 5 2026 so late-Oct orders arriving early Nov can match)
    s1_raw_rows = []
    for r in range(2, s1.max_row + 1):
        norm = s1.cell(r, 2).value
        if not norm:
            continue
        dt = parse_date_s1(s1.cell(r, 8).value)
        if not dt or not (datetime.date(2026, 2, 25) <= dt <= datetime.date(2026, 11, 5)):
            continue
        # Only track Mar-Oct as mandatory; Feb 25-28 & Nov 1-5 only used if matched
        in_core = datetime.date(2026, 3, 1) <= dt <= datetime.date(2026, 10, 31)
        s1_raw_rows.append({
            'row': r,
            'raw': str(s1.cell(r, 1).value or '').strip(),
            'norm': norm,
            'unit': str(s1.cell(r, 3).value or '').strip(),
            'qty': to_float(s1.cell(r, 4).value),
            'price': to_float(s1.cell(r, 5).value),
            'tot': to_float(s1.cell(r, 6).value),
            'dt': dt,
            'in_core': in_core,
        })

    # 2. Load Sheet2 rows
    s2_raw_rows = []
    for r in range(2, s2.max_row + 1):
        norm = s2.cell(r, 9).value
        if not norm:
            continue
        dt = parse_date_s2(s2.cell(r, 3).value)
        order = str(s2.cell(r, 1).value or '').strip()
        s2_raw_rows.append({
            'row': r,
            'order': order,
            'dt': dt,
            'raw': str(s2.cell(r, 8).value or '').strip(),
            'norm': norm,
            'unit': str(s2.cell(r, 10).value or '').strip(),
            'qty': to_float(s2.cell(r, 11).value),
            'price': to_float(s2.cell(r, 12).value),
            'tot': to_float(s2.cell(r, 14).value),
        })

    # Group Sheet2 by (order, norm) so same good in same order (e.g., multiple colors) forms ONE candidate
    s2_by_order_norm = defaultdict(list)
    for row in s2_raw_rows:
        s2_by_order_norm[(row['order'], row['norm'])].append(row)

    s2_groups = []
    for (order, norm), rows in s2_by_order_norm.items():
        if norm == 'Округление':
            # Keep rounding separate (never matched to Sheet1 goods)
            for row in rows:
                s2_groups.append({
                    'order': order, 'norm': norm, 'dt': row['dt'],
                    'qty': row['qty'], 'tot': row['tot'],
                    'units': {row['unit']} if row['unit'] else set(),
                    'rows': [row], 'is_grouped': False
                })
        else:
            s2_groups.append({
                'order': order, 'norm': norm, 'dt': rows[0]['dt'],
                'qty': sum(x['qty'] for x in rows),
                'tot': sum(x['tot'] for x in rows),
                'units': {x['unit'] for x in rows if x['unit']},
                'rows': rows,
                'is_grouped': len(rows) > 1
            })

    # Index Sheet1 individual rows AND Sheet1 grouped by (date, norm)
    s1_used = set()  # set of s1 row numbers used
    s2_used = set()  # set of s2_groups indices used

    s1_by_norm = defaultdict(list)
    for idx, row in enumerate(s1_raw_rows):
        s1_by_norm[row['norm']].append(row)

    matches = []  # list of dicts representing output rows

    # --- PASS 1: Exact 1-to-1 (Sheet2 single row OR grouped-within-order) vs SINGLE Sheet1 row ---
    # Score: prefer exact amount (diff <= 5000) and day_diff in [0..5] (S1 date >= S2 date)
    cand_p1 = []
    for g_idx, g in enumerate(s2_groups):
        if g['norm'] == 'Округление' or not g['dt']:
            continue
        for r1 in s1_by_norm.get(g['norm'], []):
            day_diff = (r1['dt'] - g['dt']).days
            if -2 <= day_diff <= 10:
                amt_diff = abs(r1['tot'] - g['tot'])
                qty_diff = abs(r1['qty'] - g['qty'])
                rel = amt_diff / abs(g['tot']) if g['tot'] != 0 else (0 if amt_diff == 0 else 999)
                if amt_diff <= 5000 or (qty_diff < 0.01 and rel <= 0.03):
                    # Penalty: strongly prefer 0 <= day_diff <= 4 and exact amount
                    dt_pen = 0 if 0 <= day_diff <= 4 else (abs(day_diff) + 5)
                    exact_pen = 0 if amt_diff <= 100 else (1 if amt_diff <= 5000 else 2)
                    cand_p1.append((exact_pen, dt_pen, amt_diff, g_idx, r1))

    cand_p1.sort(key=lambda x: (x[0], x[1], x[2]))
    for exact_pen, dt_pen, amt_diff, g_idx, r1 in cand_p1:
        if g_idx in s2_used or r1['row'] in s1_used:
            continue
        s2_used.add(g_idx)
        s1_used.add(r1['row'])
        g = s2_groups[g_idx]
        day_diff = (r1['dt'] - g['dt']).days
        mtype = 'Grouped (S2 order)' if g['is_grouped'] else '1-to-1 Exact'
        if amt_diff > 5000:
            mtype += ' (close)'
        matches.append({
            'g': g, 's1_rows': [r1], 'match_type': mtype,
            'day_diff': day_diff, 'status': 'Matched (Exact)' if amt_diff <= 5000 else 'Matched (Close)'
        })

    # --- PASS 2: Unmatched single Sheet2 row vs SINGLE Sheet1 row (slightly wider window -3..+14, exact amount <= 5000) ---
    cand_p2 = []
    for g_idx, g in enumerate(s2_groups):
        if g_idx in s2_used or g['norm'] == 'Округление' or not g['dt']:
            continue
        for r1 in s1_by_norm.get(g['norm'], []):
            if r1['row'] in s1_used:
                continue
            day_diff = (r1['dt'] - g['dt']).days
            if -5 <= day_diff <= 20:
                amt_diff = abs(r1['tot'] - g['tot'])
                if amt_diff <= 5000:
                    dt_pen = abs(day_diff - 1)
                    cand_p2.append((dt_pen, amt_diff, g_idx, r1))
    cand_p2.sort(key=lambda x: (x[0], x[1]))
    for dt_pen, amt_diff, g_idx, r1 in cand_p2:
        if g_idx in s2_used or r1['row'] in s1_used:
            continue
        s2_used.add(g_idx)
        s1_used.add(r1['row'])
        g = s2_groups[g_idx]
        matches.append({
            'g': g, 's1_rows': [r1],
            'match_type': 'Grouped (S2 order)' if g['is_grouped'] else '1-to-1 Exact (date shift)',
            'day_diff': (r1['dt'] - g['dt']).days,
            'status': 'Matched (Date Shift)'
        })

    # --- PASS 3: Unmatched Sheet2 group vs GROUPED Sheet1 rows on same date ---
    s1_by_dt_norm = defaultdict(list)
    for r1 in s1_raw_rows:
        if r1['row'] not in s1_used:
            s1_by_dt_norm[(r1['dt'], r1['norm'])].append(r1)

    for g_idx, g in enumerate(s2_groups):
        if g_idx in s2_used or g['norm'] == 'Округление' or not g['dt']:
            continue
        # look for a (dt, norm) with >= 2 unused S1 rows whose sum matches g['tot']
        best = None
        for (dt1, norm1), rows1 in s1_by_dt_norm.items():
            if norm1 != g['norm']:
                continue
            avail = [x for x in rows1 if x['row'] not in s1_used]
            if len(avail) < 2:
                continue
            day_diff = (dt1 - g['dt']).days
            if -3 <= day_diff <= 14:
                tot1 = sum(x['tot'] for x in avail)
                amt_diff = abs(tot1 - g['tot'])
                rel = amt_diff / abs(g['tot']) if g['tot'] != 0 else 999
                if amt_diff <= 5000 or rel <= 0.05:
                    score = (0 if amt_diff <= 5000 else 1, abs(day_diff - 1), amt_diff)
                    if best is None or score < best[0]:
                        best = (score, avail, day_diff, amt_diff)
        if best:
            _, avail, day_diff, amt_diff = best
            s2_used.add(g_idx)
            for x in avail:
                s1_used.add(x['row'])
            matches.append({
                'g': g, 's1_rows': avail,
                'match_type': 'Grouped (both)' if g['is_grouped'] else 'Grouped (S1 date)',
                'day_diff': day_diff,
                'status': 'Matched (Exact)' if amt_diff <= 5000 else 'Matched (Close)'
            })

    # --- PASS 4: Unmatched Sheet2 group vs closest SINGLE Sheet1 row (same norm, -3..+14 days, partial/diff review) ---
    cand_p4 = []
    for g_idx, g in enumerate(s2_groups):
        if g_idx in s2_used or g['norm'] == 'Округление' or not g['dt']:
            continue
        for r1 in s1_by_norm.get(g['norm'], []):
            if r1['row'] in s1_used:
                continue
            day_diff = (r1['dt'] - g['dt']).days
            if -3 <= day_diff <= 12:
                amt_diff = abs(r1['tot'] - g['tot'])
                rel = amt_diff / abs(g['tot']) if g['tot'] != 0 else 999
                # Only pair if within 25% or qty matches within 25%
                if rel <= 0.30:
                    cand_p4.append((abs(day_diff - 1), amt_diff, g_idx, r1))
    cand_p4.sort(key=lambda x: (x[0], x[1]))
    for _, amt_diff, g_idx, r1 in cand_p4:
        if g_idx in s2_used or r1['row'] in s1_used:
            continue
        s2_used.add(g_idx)
        s1_used.add(r1['row'])
        g = s2_groups[g_idx]
        matches.append({
            'g': g, 's1_rows': [r1],
            'match_type': 'Possible Match (Review)',
            'day_diff': (r1['dt'] - g['dt']).days,
            'status': 'Review Diff'
        })

    # --- PASS 5: Remaining unmatched Sheet2 lines (expanded into individual S2 rows unless rounding? Keep grouped by order if >1 or individual? Let's keep grouped if >1 so user can still see order total!) ---
    for g_idx, g in enumerate(s2_groups):
        if g_idx in s2_used:
            continue
        if g['norm'] == 'Округление':
            matches.append({
                'g': g, 's1_rows': [],
                'match_type': 'Rounding',
                'day_diff': None,
                'status': 'S2 Rounding'
            })
        else:
            matches.append({
                'g': g, 's1_rows': [],
                'match_type': 'Grouped (S2 order)' if g['is_grouped'] else 'Single',
                'day_diff': None,
                'status': 'S2 Only'
            })

    # --- PASS 6: Remaining unmatched Sheet1 CORE rows (Mar 1 - Oct 31 2026) ---
    for r1 in s1_raw_rows:
        if r1['row'] in s1_used or not r1['in_core']:
            continue
        matches.append({
            'g': None, 's1_rows': [r1],
            'match_type': 'Single',
            'day_diff': None,
            'status': 'S1 Only (M-O)'
        })

    # Sort chronologically: by S2 date (if present) else S1 date, then Order №, then normalized_name
    def sort_key(m):
        if m['g'] and m['g']['dt']:
            d = m['g']['dt']
        elif m['s1_rows'] and m['s1_rows'][0]['dt']:
            d = m['s1_rows'][0]['dt']
        else:
            d = datetime.date(2099, 12, 31)
        order = m['g']['order'] if m['g'] else 'ZZZZZZ'
        norm = m['g']['norm'] if m['g'] else m['s1_rows'][0]['norm']
        return (d, order, norm)

    matches.sort(key=sort_key)

    # Build Order_Match sheet
    if 'Order_Match' in wb.sheetnames:
        del wb['Order_Match']
    ws = wb.create_sheet('Order_Match', index=2)  # Put right after Sheet1 & Sheet2

    headers = [
        'Status',
        'Match Type',
        'Order № (S2)',
        'S2 Order Date',
        'S1 Income Date',
        'Days (S1−S2)',
        'normalized_name',
        'S2 Qty',
        'S1 Qty',
        'Qty Diff',
        'S2 Total',
        'S1 Total',
        'Amount Diff (S1−S2)',
        'S2 Units',
        'S1 Units',
        'S2 Row #(s)',
        'S1 Row #(s)',
        'S2 Original Name(s)',
        'S1 Original Name(s)',
    ]

    hdr_fill = PatternFill('solid', fgColor='1B365D')
    hdr_font = Font(color='FFFFFF', bold=True, size=10)
    ok_fill = PatternFill('solid', fgColor='E8F5E9')
    close_fill = PatternFill('solid', fgColor='E3F2FD')
    warn_fill = PatternFill('solid', fgColor='FFF8E1')
    bad_fill = PatternFill('solid', fgColor='FCE4EC')
    grey_fill = PatternFill('solid', fgColor='F1F3F5')
    thin = Side(style='thin', color='D0D7DE')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 30

    for idx, m in enumerate(matches, start=2):
        g = m['g']
        r1s = m['s1_rows']

        s2_order = g['order'] if g else ''
        s2_dt = g['dt'] if g else None
        s1_dt = r1s[0]['dt'] if r1s else None
        norm = g['norm'] if g else r1s[0]['norm']
        s2_qty = g['qty'] if g else 0.0
        s1_qty = sum(x['qty'] for x in r1s) if r1s else 0.0
        s2_tot = g['tot'] if g else 0.0
        s1_tot = sum(x['tot'] for x in r1s) if r1s else 0.0
        s2_units = ', '.join(sorted(g['units'])) if g else ''
        s1_units = ', '.join(sorted({x['unit'] for x in r1s if x['unit']})) if r1s else ''
        s2_row_nums = ', '.join(str(x['row']) for x in g['rows']) if g else ''
        s1_row_nums = ', '.join(str(x['row']) for x in r1s) if r1s else ''
        s2_raws = ' | '.join(x['raw'] for x in g['rows']) if g else ''
        s1_raws = ' | '.join(x['raw'] for x in r1s) if r1s else ''

        ws.cell(idx, 1, m['status'])
        ws.cell(idx, 2, m['match_type'])
        ws.cell(idx, 3, s2_order)
        ws.cell(idx, 4, s2_dt)
        ws.cell(idx, 5, s1_dt)
        ws.cell(idx, 6, f'=IF(OR(D{idx}="",E{idx}=""),"",E{idx}-D{idx})')
        ws.cell(idx, 7, norm)
        ws.cell(idx, 8, s2_qty if g else None)
        ws.cell(idx, 9, s1_qty if r1s else None)
        ws.cell(idx, 10, f'=IF(AND(H{idx}="",I{idx}=""),"",N(I{idx})-N(H{idx}))')
        ws.cell(idx, 11, s2_tot if g else None)
        ws.cell(idx, 12, s1_tot if r1s else None)
        ws.cell(idx, 13, f'=N(L{idx})-N(K{idx})')
        ws.cell(idx, 14, s2_units)
        ws.cell(idx, 15, s1_units)
        ws.cell(idx, 16, s2_row_nums)
        ws.cell(idx, 17, s1_row_nums)
        ws.cell(idx, 18, s2_raws)
        ws.cell(idx, 19, s1_raws)

        st = m['status']
        fill = ok_fill if 'Exact' in st else (
            close_fill if ('Close' in st or 'Date Shift' in st) else (
                warn_fill if ('Review' in st or 'S1 Only' in st) else (
                    grey_fill if 'Rounding' in st else bad_fill
                )
            )
        )
        for c in range(1, 20):
            cell = ws.cell(idx, c)
            cell.border = border
            cell.alignment = Alignment(vertical='center', wrap_text=(c in (18, 19)))
        ws.cell(idx, 1).fill = fill
        ws.cell(idx, 1).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(idx, 2).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(idx, 3).alignment = Alignment(horizontal='center', vertical='center')
        ws.cell(idx, 4).number_format = 'YYYY-MM-DD'
        ws.cell(idx, 5).number_format = 'YYYY-MM-DD'
        ws.cell(idx, 6).number_format = '0;-0;0'
        ws.cell(idx, 6).alignment = Alignment(horizontal='center', vertical='center')
        for c in (8, 9, 10, 11, 12, 13):
            ws.cell(idx, c).number_format = '#,##0.00;-#,##0.00;0.00'
        for c in (14, 15, 16, 17):
            ws.cell(idx, c).alignment = Alignment(horizontal='center', vertical='center')

    # Total row
    tot_r = len(matches) + 2
    ws.cell(tot_r, 1, 'TOTAL').font = Font(bold=True)
    ws.cell(tot_r, 2, f'=COUNTA(A2:A{tot_r-1})&" lines"').font = Font(bold=True)
    for c in (8, 9, 10, 11, 12, 13):
        col = get_column_letter(c)
        cell = ws.cell(tot_r, c, f'=SUM({col}2:{col}{tot_r-1})')
        cell.font = Font(bold=True)
        cell.number_format = '#,##0.00;-#,##0.00;0.00'
    tot_fill = PatternFill('solid', fgColor='E9ECEF')
    for c in range(1, 20):
        ws.cell(tot_r, c).fill = tot_fill
        ws.cell(tot_r, c).border = border

    widths = [
        20, 22, 12, 13, 13, 12,   # status..days
        36,                        # normalized_name
        11, 11, 11,                # qty
        16, 16, 16,                # totals
        10, 10,                    # units
        12, 12,                    # row nums
        48, 38                     # original names
    ]
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = 'H2'
    ws.auto_filter.ref = f'A1:S{tot_r-1}'

    wb.save(PATH)

    # Stats
    from collections import Counter
    st_cnt = Counter(m['status'] for m in matches)
    s2_sum = sum((m['g']['tot'] if m['g'] else 0) for m in matches)
    s1_sum = sum((sum(x['tot'] for x in m['s1_rows']) if m['s1_rows'] else 0) for m in matches)
    s2_matched_sum = sum((m['g']['tot'] if m['g'] else 0) for m in matches if m['s1_rows'])
    print(f'Saved Order_Match sheet in {PATH} ({len(matches)} rows)')
    for k, v in st_cnt.most_common():
        print(f'  {k:22s}: {v:4d} lines')
    print(f'Total S2 in Order_Match: {s2_sum:,.2f} (matched to S1: {s2_matched_sum:,.2f} = {s2_matched_sum/s2_sum*100:.1f}%)')
    print(f'Total S1 in Order_Match: {s1_sum:,.2f}')
    print(f'Grouped S2-order lines matched: {sum(1 for m in matches if m["g"] and m["g"]["is_grouped"] and m["s1_rows"])}')

if __name__ == '__main__':
    main()
