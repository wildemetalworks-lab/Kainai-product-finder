"""Reads production from the daily Pressing Report workbook (one tab per day, "Dec 08,2026").

Usage: python3 tools/press_loader.py "<YYYY-Mnn-Dnn Pressing Report>.xlsx" out.json

Each day tab has four blocks (Plant 1 Day, Plant 2 Day, Plant 1 Night, Plant 2 Night).
Plant 1 = Sea Biscuit (old plant), Plant 2 = Steffany (new plant).
In a block: column A = crew role, B = name, C = line notes, F = product ID, G = format,
S = MT pressed; the shift note sits on the "Total Metric Tons pressed" row (column K).
Writes one row per plant shift, in the shape build_dashboard.js expects.
"""
import datetime as dt
import json
import re
import sys

import openpyxl

MON = {m: i for i, m in enumerate(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], 1)}
TAB = re.compile(r'^([A-Z][a-z]{2}) (\d{1,2}),(\d{4})$')
HEAD = re.compile(r'^Plant\s*([12])\s+(Day|Night)', re.I)
# The six crew foremen ranked on the dashboard; spelling variants seen in the reports map to one name.
FOREMEN = {'mason': 'Mason', 'isaiah': 'Isaiah', 'stephen': 'Stephen', 'stephan': 'Stephen', 'stevie': 'Stephen',
           'stevie w': 'Stephen', 'sabrina': 'Sabrina', 'sbrina': 'Sabrina', 'alvin': 'Alvin', 'avin': 'Alvin',
           'big al': 'Alvin', 'quentin': 'Quentin'}


def foreman(v):
    return FOREMEN.get(re.sub(r'\s+', ' ', str(v or '')).strip().lower(), '')


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def read_day(ws, date):
    blocks, cur = [], None
    for row in ws.iter_rows(values_only=True):
        cells = list(row) + [None] * 20
        a = str(cells[0] or '').strip()
        m = HEAD.match(a)
        if m:
            cur = {'date': date, 'plant': 'Plant ' + m.group(1), 'shift': m.group(2).capitalize(), 'mt': 0.0, 'crew': 0,
                   'hcut_mt': 0.0, 'fcut_mt': 0.0, 'bbmag_mt': 0.0, 'bbraw_mt': 0.0, 'products': [], 'notes': [], 'foreman': ''}
            blocks.append(cur)
            continue
        if cur is None:
            continue
        name, note, prod, fmt, mt = cells[1], cells[2], cells[5], cells[6], num(cells[18])
        if a.lower().startswith('crew for'):
            cur['foreman'] = foreman(name)
        if a.startswith(('Crew', 'Trainee')):
            if name not in (None, ''):
                cur['crew'] += 1
            if note not in (None, ''):
                cur['notes'].append((f'{name}: ' if name else '') + str(note).strip())
            if mt:
                cur['mt'] += mt
                f = str(fmt or '').lower()
                key = 'hcut_mt' if 'h/cut' in f else 'fcut_mt' if 'f/cut' in f else 'bbmag_mt' if 'mag' in f else 'bbraw_mt' if 'big bale' in f else None
                if key:
                    cur[key] += mt
            if prod not in (None, '') and str(prod).strip() not in cur['products']:
                cur['products'].append(str(prod).strip())
        elif str(cells[6] or '').startswith('Total Metric Tons'):
            for v in cells[7:20]:
                if isinstance(v, str) and v.strip() and not v.startswith('Cans Loaded'):
                    cur['notes'].insert(0, v.strip())
    out = []
    for b in blocks:
        out.append({'key': f"{date} {b['plant']} {b['shift']}", 'date': date, 'plant': b['plant'], 'shift': b['shift'],
                    'mt': round(b['mt'], 3), 'crew': b['crew'], 'hcut_mt': round(b['hcut_mt'], 3), 'fcut_mt': round(b['fcut_mt'], 3),
                    'bbmag_mt': round(b['bbmag_mt'], 3), 'bbraw_mt': round(b['bbraw_mt'], 3),
                    'products': ', '.join(b['products']), 'note': ' · '.join(b['notes']), 'foreman': b['foreman']})
    return out


def main():
    src, out = sys.argv[1], sys.argv[2]
    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    rows, totals = [], {}
    for name in wb.sheetnames:
        m = TAB.match(name.strip())
        if not m or m.group(1) not in MON:
            continue
        date = f'{m.group(3)}-{MON[m.group(1)]:02d}-{int(m.group(2)):02d}'
        ws = wb[name]
        day = read_day(ws, date)
        rows += day
        for r in ws.iter_rows(min_row=1, max_row=1, values_only=True):
            totals[date] = next((v for v in r if isinstance(v, (int, float))), None)
    rows.sort(key=lambda r: (r['date'], r['plant'], r['shift'] != 'Day'))
    # Check each day's four shifts against the sheet's own Total.
    off = [(d, round(sum(r['mt'] for r in rows if r['date'] == d), 2), round(t, 2)) for d, t in totals.items()
           if t is not None and abs(sum(r['mt'] for r in rows if r['date'] == d) - t) > 0.05]
    json.dump(rows, open(out, 'w'))
    days = sorted({r['date'] for r in rows})
    print(f'{len(rows)} shift rows, {len(days)} days ({days[0]} to {days[-1]}); days not matching the sheet total: {len(off)}')
    for o in off[:20]:
        print('  ', o)


if __name__ == '__main__':
    main()
