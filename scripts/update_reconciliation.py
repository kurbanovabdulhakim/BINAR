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
    s = str(v).strip()[:10]
    try:
        return datetime.date.fromisoformat(s)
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

def fmt_date_list(dates, max_items=10):
    if not dates:
        return ''
    s = sorted(dates)
    strs = [d.strftime('%Y-%m-%d') for d in s]
    if len(strs) <= max_items:
        return ', '.join(strs)
    return ', '.join(strs[:max_items]) + f' (+{len(strs)-max_items} more)'

def fmt_list(items, max_items=8, sep='; '):
    if not items:
        return ''
    s = sorted(items)
    if len(s) <= max_items:
        return sep.join(s)
    return sep.join(s[:max_items]) + f' (+{len(s)-max_items} more)'

def main():
    wb = openpyxl.load_workbook(PATH)
    s1 = wb['Sheet1']
    s2 = wb['Sheet2']

    s1_info = defaultdict(lambda: {
        'raws': set(), 'units': set(), 'dates_all': [], 'dates_mo': [],
        'qty_all': 0.0, 'qty_mo': 0.0, 'tot_all': 0.0, 'tot_mo': 0.0,
        'rows_all': 0, 'rows_mo': 0
    })
    s2_info = defaultdict(lambda: {
        'raws': set(), 'units': set(), 'dates': [], 'orders': set(),
        'qty': 0.0, 'tot': 0.0, 'rows': 0
    })

    for r in range(2, s1.max_row + 1):
        norm = s1.cell(r, 2).value
        if not norm:
            continue
        raw = str(s1.cell(r, 1).value or '').strip()
        unit = str(s1.cell(r, 3).value or '').strip()
        qty = to_float(s1.cell(r, 4).value)
        tot = to_float(s1.cell(r, 6).value)
        dt = parse_date_s1(s1.cell(r, 8).value)

        d = s1_info[norm]
        if raw: d['raws'].add(raw)
        if unit: d['units'].add(unit)
        if dt: d['dates_all'].append(dt)
        d['qty_all'] += qty
        d['tot_all'] += tot
        d['rows_all'] += 1

        if dt and datetime.date(2026, 3, 1) <= dt <= datetime.date(2026, 10, 31):
            d['dates_mo'].append(dt)
            d['qty_mo'] += qty
            d['tot_mo'] += tot
            d['rows_mo'] += 1

    for r in range(2, s2.max_row + 1):
        norm = s2.cell(r, 9).value
        if not norm:
            continue
        raw = str(s2.cell(r, 8).value or '').strip()
        unit = str(s2.cell(r, 10).value or '').strip()
        qty = to_float(s2.cell(r, 11).value)
        tot = to_float(s2.cell(r, 14).value)
        dt = parse_date_s2(s2.cell(r, 3).value)
        order = str(s2.cell(r, 1).value or '').strip()

        d = s2_info[norm]
        if raw: d['raws'].add(raw)
        if unit: d['units'].add(unit)
        if dt: d['dates'].append(dt)
        if order: d['orders'].add(order)
        d['qty'] += qty
        d['tot'] += tot
        d['rows'] += 1

    all_names = list(set(s1_info.keys()) | set(s2_info.keys()))
    def sort_key(n):
        in1 = n in s1_info
        in2 = n in s2_info
        grp = 0 if (in1 and in2) else (1 if in2 else 2)
        return (grp, -abs(s2_info[n]['tot']) if in2 else 0, -abs(s1_info[n]['tot_mo']) if in1 else 0, -abs(s1_info[n]['tot_all']) if in1 else 0, n)
    all_names.sort(key=sort_key)

    if 'Reconciliation' in wb.sheetnames:
        del wb['Reconciliation']
    ws = wb.create_sheet('Reconciliation')

    headers = [
        'normalized_name',
        'Status',
        'Check Flag',
        # Numeric comparison (Mar-Oct focus + All)
        'S1 Qty (Mar-Oct)',
        'S2 Qty',
        'Qty Diff (S1-S2)',
        'S1 Total (Mar-Oct)',
        'S2 Total',
        'Amount Diff (S1-S2)',
        'Diff %',
        'S1 Avg Price (M-O)',
        'S2 Avg Price',
        # Row counts
        'S1 Rows (All)',
        'S1 Rows (M-O)',
        'S2 Rows',
        # Units
        'S1 Units',
        'S2 Units',
        'Unit Check',
        # Dates
        'S1 Date Range (All)',
        'S2 Date Range',
        'Date Overlap?',
        'S1 Dates (Mar-Oct)',
        'S2 Dates',
        'Exact Shared Dates',
        # Audit references
        'Sheet2 Order №s',
        'S1 Total (All Time)',
        'S1 Original Names',
        'S2 Original Names',
    ]

    hdr_fill = PatternFill('solid', fgColor='1B365D')
    hdr_font = Font(color='FFFFFF', bold=True, size=10)
    ok_fill = PatternFill('solid', fgColor='E8F5E9')
    warn_fill = PatternFill('solid', fgColor='FFF8E1')
    bad_fill = PatternFill('solid', fgColor='FCE4EC')
    info_fill = PatternFill('solid', fgColor='E3F2FD')
    thin = Side(style='thin', color='D0D7DE')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 34

    s1_last = s1.max_row
    s2_last = s2.max_row

    # Normalize unit synonyms just for the Unit Check helper column
    def norm_unit_set(us):
        mp = {'m': 'м', 'м': 'м', 'шт': 'шт', 'кг': 'кг', 'меш': 'шт', 'пачка': 'пачка', 'лист': 'шт', 'рулон': 'шт'}
        return {mp.get(u.lower(), u.lower()) for u in us if u}

    for idx, name in enumerate(all_names, start=2):
        d1 = s1_info.get(name)
        d2 = s2_info.get(name)

        ws.cell(idx, 1, name)

        # Status (live formula)
        ws.cell(idx, 2, f'=IF(AND(M{idx}>0,O{idx}>0),"Matched",IF(M{idx}>0,"Sheet1 Only","Sheet2 Only"))')

        # Check Flag (live formula)
        ws.cell(idx, 3, (
            f'=IF(B{idx}="Sheet2 Only","S2 Only",'
            f'IF(B{idx}="Sheet1 Only",IF(N{idx}=0,"Outside Mar-Oct","S1 Only (M-O)"),'
            f'IF(N{idx}=0,"S1 Outside Mar-Oct",'
            f'IF(AND(ABS(I{idx})<=5000,ABS(F{idx})<0.01),"Exact Match",'
            f'IF(ABS(J{idx})<=0.05,"Close (<5%)","Review Diff")))))'
        ))

        # S1 Qty (Mar-Oct) live SUMIFS
        ws.cell(idx, 4, f'=SUMIFS(Sheet1!$D$2:$D${s1_last},Sheet1!$B$2:$B${s1_last},A{idx},Sheet1!$H$2:$H${s1_last},">=2026-03-01",Sheet1!$H$2:$H${s1_last},"<=2026-10-31")')
        # S2 Qty live SUMIF
        ws.cell(idx, 5, f'=SUMIF(Sheet2!$I$2:$I${s2_last},A{idx},Sheet2!$K$2:$K${s2_last})')
        # Qty Diff
        ws.cell(idx, 6, f'=D{idx}-E{idx}')

        # S1 Total (Mar-Oct) live SUMIFS
        ws.cell(idx, 7, f'=SUMIFS(Sheet1!$F$2:$F${s1_last},Sheet1!$B$2:$B${s1_last},A{idx},Sheet1!$H$2:$H${s1_last},">=2026-03-01",Sheet1!$H$2:$H${s1_last},"<=2026-10-31")')
        # S2 Total live SUMIF
        ws.cell(idx, 8, f'=SUMIF(Sheet2!$I$2:$I${s2_last},A{idx},Sheet2!$N$2:$N${s2_last})')
        # Amount Diff
        ws.cell(idx, 9, f'=G{idx}-H{idx}')
        # Diff %
        ws.cell(idx, 10, f'=IF(H{idx}=0,"",I{idx}/H{idx})')

        # Avg Prices (weighted)
        ws.cell(idx, 11, f'=IF(D{idx}=0,"",G{idx}/D{idx})')
        ws.cell(idx, 12, f'=IF(E{idx}=0,"",H{idx}/E{idx})')

        # Row counts (live formulas)
        ws.cell(idx, 13, f'=COUNTIF(Sheet1!$B$2:$B${s1_last},A{idx})')
        ws.cell(idx, 14, f'=COUNTIFS(Sheet1!$B$2:$B${s1_last},A{idx},Sheet1!$H$2:$H${s1_last},">=2026-03-01",Sheet1!$H$2:$H${s1_last},"<=2026-10-31")')
        ws.cell(idx, 15, f'=COUNTIF(Sheet2!$I$2:$I${s2_last},A{idx})')

        # Units
        u1 = ', '.join(sorted(d1['units'])) if d1 else ''
        u2 = ', '.join(sorted(d2['units'])) if d2 else ''
        ws.cell(idx, 16, u1)
        ws.cell(idx, 17, u2)
        if d1 and d2:
            if norm_unit_set(d1['units']) == norm_unit_set(d2['units']):
                u_chk = 'Same'
            elif norm_unit_set(d1['units']) & norm_unit_set(d2['units']):
                u_chk = 'Partial'
            else:
                u_chk = 'Different'
        else:
            u_chk = ''
        ws.cell(idx, 18, u_chk)

        # Dates
        if d1 and d1['dates_all']:
            s1_min, s1_max = min(d1['dates_all']), max(d1['dates_all'])
            s1_rng = s1_min.strftime('%Y-%m-%d') if s1_min == s1_max else f'{s1_min.strftime("%Y-%m-%d")} .. {s1_max.strftime("%Y-%m-%d")}'
        else:
            s1_rng = ''
        if d2 and d2['dates']:
            s2_min, s2_max = min(d2['dates']), max(d2['dates'])
            s2_rng = s2_min.strftime('%Y-%m-%d') if s2_min == s2_max else f'{s2_min.strftime("%Y-%m-%d")} .. {s2_max.strftime("%Y-%m-%d")}'
        else:
            s2_rng = ''

        s1_dset_mo = set(d1['dates_mo']) if d1 else set()
        s2_dset = set(d2['dates']) if d2 else set()
        shared_dates = s1_dset_mo & s2_dset
        overlap = 'Yes' if shared_dates else ('No' if (s1_dset_mo and s2_dset) else '')

        ws.cell(idx, 19, s1_rng)
        ws.cell(idx, 20, s2_rng)
        ws.cell(idx, 21, overlap)
        ws.cell(idx, 22, fmt_date_list(s1_dset_mo, max_items=10))
        ws.cell(idx, 23, fmt_date_list(s2_dset, max_items=10))
        ws.cell(idx, 24, fmt_date_list(shared_dates, max_items=10))

        # Audit refs
        ws.cell(idx, 25, fmt_list(d2['orders'], max_items=10, sep=', ') if d2 else '')
        ws.cell(idx, 26, f'=SUMIF(Sheet1!$B$2:$B${s1_last},A{idx},Sheet1!$F$2:$F${s1_last})')
        ws.cell(idx, 27, fmt_list(d1['raws'], max_items=10, sep=' | ') if d1 else '')
        ws.cell(idx, 28, fmt_list(d2['raws'], max_items=10, sep=' | ') if d2 else '')

        # Styling & number formats
        in1 = d1 is not None
        in2 = d2 is not None
        for c in range(1, 29):
            cell = ws.cell(idx, c)
            cell.border = border
            cell.alignment = Alignment(vertical='center', wrap_text=(c in (22, 23, 24, 25, 27, 28)))

        if in1 and in2:
            ws.cell(idx, 2).fill = ok_fill
            # Highlight Check Flag based on Python preview
            diff_amt = d1['tot_mo'] - d2['tot']
            diff_qty = d1['qty_mo'] - d2['qty']
            pct = (diff_amt / d2['tot']) if d2['tot'] != 0 else 999
            if d1['rows_mo'] == 0:
                ws.cell(idx, 3).fill = info_fill
            elif abs(diff_amt) <= 5000 and abs(diff_qty) < 0.01:
                ws.cell(idx, 3).fill = ok_fill
            elif abs(pct) <= 0.05:
                ws.cell(idx, 3).fill = ok_fill
            else:
                ws.cell(idx, 3).fill = warn_fill
        elif in2:
            ws.cell(idx, 2).fill = bad_fill
            ws.cell(idx, 3).fill = bad_fill
        else:
            ws.cell(idx, 2).fill = warn_fill
            ws.cell(idx, 3).fill = info_fill if d1['rows_mo'] == 0 else warn_fill

        if u_chk == 'Different':
            ws.cell(idx, 18).fill = warn_fill
        elif u_chk == 'Same':
            ws.cell(idx, 18).fill = ok_fill

        if overlap == 'Yes':
            ws.cell(idx, 21).fill = ok_fill
        elif overlap == 'No':
            ws.cell(idx, 21).fill = warn_fill

        for c in (2, 3, 18, 21):
            ws.cell(idx, c).alignment = Alignment(horizontal='center', vertical='center')

        for c in (4, 5, 6):
            ws.cell(idx, c).number_format = '#,##0.00;-#,##0.00;0.00'
        for c in (7, 8, 9, 11, 12, 26):
            ws.cell(idx, c).number_format = '#,##0.00;-#,##0.00;0.00'
        ws.cell(idx, 10).number_format = '0.0%'
        for c in (13, 14, 15):
            ws.cell(idx, c).number_format = '#,##0'

    # Total row
    tot_r = len(all_names) + 2
    ws.cell(tot_r, 1, 'TOTAL').font = Font(bold=True)
    ws.cell(tot_r, 2, f'=COUNTIF(B2:B{tot_r-1},"Matched")&" matched"').font = Font(bold=True)
    ws.cell(tot_r, 3, f'=COUNTIF(C2:C{tot_r-1},"Exact Match")&" exact"').font = Font(bold=True)
    for c in (4, 5, 6, 7, 8, 9, 13, 14, 15, 26):
        col = get_column_letter(c)
        cell = ws.cell(tot_r, c, f'=SUM({col}2:{col}{tot_r-1})')
        cell.font = Font(bold=True)
        cell.number_format = '#,##0' if c in (13, 14, 15) else '#,##0.00;-#,##0.00;0.00'
    ws.cell(tot_r, 10, f'=IF(H{tot_r}=0,"",I{tot_r}/H{tot_r})').number_format = '0.0%'
    ws.cell(tot_r, 10).font = Font(bold=True)
    tot_fill = PatternFill('solid', fgColor='E9ECEF')
    for c in range(1, 29):
        ws.cell(tot_r, c).fill = tot_fill
        ws.cell(tot_r, c).border = border

    widths = [
        38, 13, 18,             # name, status, flag
        14, 12, 14,             # qty
        18, 18, 18, 9,          # totals, diff, %
        15, 14,                 # avg price
        10, 10, 9,              # row counts
        12, 12, 11,             # units
        23, 23, 12,             # date ranges, overlap
        28, 28, 26,             # date lists
        26, 18, 40, 48          # orders, all-time total, raw names
    ]
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    ws.freeze_panes = 'D2'
    ws.auto_filter.ref = f'A1:AB{tot_r-1}'

    wb.save(PATH)
    # Count exact/close/review flags for report
    exact_cnt = 0
    close_cnt = 0
    review_cnt = 0
    date_ov_cnt = 0
    for name in all_names:
        d1 = s1_info.get(name)
        d2 = s2_info.get(name)
        if d1 and d2:
            if set(d1['dates_mo']) & set(d2['dates']):
                date_ov_cnt += 1
            da = d1['tot_mo'] - d2['tot']
            dq = d1['qty_mo'] - d2['qty']
            pct = (da / d2['tot']) if d2['tot'] != 0 else 999
            if d1['rows_mo'] > 0:
                if abs(da) <= 5000 and abs(dq) < 0.01:
                    exact_cnt += 1
                elif abs(pct) <= 0.05:
                    close_cnt += 1
                else:
                    review_cnt += 1

    print(f'Updated Reconciliation sheet in {PATH} ({len(all_names)} rows, 28 columns)')
    print(f'  Exact Match (diff <= 5,000 & qty matches): {exact_cnt}')
    print(f'  Close (<5% diff):                          {close_cnt}')
    print(f'  Review Diff:                               {review_cnt}')
    print(f'  Matched items with exact shared dates:     {date_ov_cnt}')

if __name__ == '__main__':
    main()
