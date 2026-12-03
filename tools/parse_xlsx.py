"""Read the KFLP shed map workbook cell by cell and write one row per lot placement:
shed, single bay number, positions covered (runway = highest number), which of the
bay's 3 rows it fills, and which lots sit between it and the runway."""
import json
import re
import sys

import openpyxl

# One-sided sheds: open (loading) side. "high" = the highest position number on the map's ruler (east end).
OPEN_SIDE = {'Shed 2': ('high', 'open east side'), 'Shed 11': ('high', 'open east side')}

SKU = re.compile(r'^\s*([A-Z]{1,2}\d{0,2}[A-Z]?-2\d-\d)\b\s*(.*)$')
COUNT = re.compile(r'\(\s*(\d+)\s*(R?)\s*\)+', re.I)
LEGEND = re.compile(r'^(groten|boot|mulder|degenst\w*|black ?water|vandenberg)\s+(1st|2nd)\s+cut\s*$', re.I)
OTHER = re.compile(r'CHAFF|REJECT|FINES|MIX', re.I)
MONTHS = {m: i + 1 for i, m in enumerate(['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY',
                                           'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'])}


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def shed_name(sheet):
    s = sheet.strip().rstrip(')')
    m = re.match(r'Shed #(\d+)', s, re.I)
    if m:
        return 'Shed ' + m.group(1)
    if s.lower().startswith('hoop'):
        return s.replace('Hoop Shed', 'Hoop shed')
    return None


def parse_sheet(ws, shed):
    # Blocks: every merged range plus every single non-empty cell not inside a merge.
    merged = {}
    blocks = []
    for m in ws.merged_cells.ranges:
        v = ws.cell(m.min_row, m.min_col).value
        blocks.append((m.min_row, m.max_row, m.min_col, m.max_col, v))
        for r in range(m.min_row, m.max_row + 1):
            for c in range(m.min_col, m.max_col + 1):
                merged[(r, c)] = True
    for row in ws.iter_rows():
        for c in row:
            if c.value not in (None, '') and (c.row, c.column) not in merged:
                blocks.append((c.row, c.row, c.column, c.column, c.value))

    counted = ''
    for b in blocks:
        if isinstance(b[4], str):
            dm = re.search(r'([A-Z]+)-(\d{1,2})-(\d{4})', b[4])
            if dm and dm.group(1) in MONTHS:
                counted = f'{dm.group(3)}-{MONTHS[dm.group(1)]:02d}-{int(dm.group(2)):02d}'
                break

    # Ruler: first row with 10+ numbers; it maps columns to bay positions.
    ruler = None
    for row in ws.iter_rows():
        nums = [(c.column, int(c.value)) for c in row if is_num(c.value)]
        if len(nums) >= 10:
            ruler = nums
            break
    pos = dict(ruler or [])
    cols = sorted(pos)
    two_sided = False
    split = None  # last column of the left side
    if ruler:
        seq = [pos[c] for c in cols]
        peak = max(range(len(seq)), key=lambda i: seq[i])
        two_sided = peak < len(seq) - 1 and seq[-1] < seq[peak]
        split = cols[peak]
    first_col, last_col = (cols[0], cols[-1]) if cols else (None, None)
    left_depth = max((pos[c] for c in cols if c <= split), default=None) if cols else None
    right_depth = max((pos[c] for c in cols if c > split), default=None) if (cols and two_sided) else None

    # Bay labels: numbers in merged blocks just left of the ruler (left bays) or just right of it (right bays).
    bays = []  # (row_from, row_to, side, bay)
    for (r0, r1, c0, c1, v) in blocks:
        if isinstance(v, str) and cols and c0 == last_col + 1 and re.match(r'^\s*(NE|NW|SE|SW)\s*\d+\s*$', v, re.I):
            bays.append((r0, r1, 'L', re.sub(r'\s+', ' ', v.strip().upper())))
            continue
        if not is_num(v) or not cols:
            continue
        if c1 < first_col:
            bays.append((r0, r1, 'L', int(v)))
        elif c0 > last_col and c0 <= last_col + 2:
            bays.append((r0, r1, 'R', int(v)))

    def bay_for(r, side):
        for (r0, r1, s, n) in bays:
            if s == side and r0 <= r <= r1:
                return n, r0, r1
        return None, None, None

    notes = {}
    out = []
    for (r0, r1, c0, c1, v) in blocks:
        if not isinstance(v, str):
            continue
        text = re.sub(r'\s+', ' ', v).strip()
        if not text or LEGEND.match(text):
            continue
        inside = cols and c0 >= first_col and c1 <= last_col
        s = SKU.match(text)
        if not inside:
            # Side notes next to the map.
            if s and re.search(r'WRONG BAY', text, re.I):
                notes[s.group(1)] = 'Marked WRONG BAY on this shed map'
            elif s:
                notes[s.group(1)] = 'Also written in a note beside this shed map (e.g. NEED TO CORRECT) - check with the shed coordinator'
            continue
        cm = COUNT.search(text)
        if s:
            lot, kind = s.group(1), 'lot'
        elif cm and re.search(r'[A-Z]{3,}', text, re.I):
            lot, kind = text[:cm.start()].strip(), 'other'
        elif OTHER.search(text) and len(text) <= 40:
            lot, kind = text, 'other'
        else:
            continue
        if not lot:
            continue
        bales = int(cm.group(1)) if cm else None
        unit = 'R' if cm and cm.group(2) else ''
        note = COUNT.sub('', s.group(2)).strip() if s and s.group(2) else ''
        flag = text if re.search(r'\?|CHECK', text, re.I) else ''

        ps = [pos[c] for c in range(c0, c1 + 1) if c in pos]
        side = 'L' if (not two_sided or c0 <= split) else 'R'
        bay, br0, br1 = bay_for(r0, side)
        if isinstance(bay, str):
            # Hoop labels span the rulers above and below the hoop: lots sit between them.
            br0, br1 = br0 + 1, br1 - 1
        if bay is None and two_sided:
            # A block drawn across the runway: use the side holding most of it.
            bay, br0, br1 = bay_for(r0, 'R' if side == 'L' else 'L')
        depth = (left_depth if side == 'L' else right_depth) if two_sided else (max(pos.values()) if pos else None)
        rows_in_bay = list(range(r0 - br0 + 1, r1 - br0 + 2)) if br0 else []
        nrows = (br1 - br0 + 1) if br0 else 0
        out.append({
            'shed': shed, 'bay': bay, 'side': side, 'lot': lot, 'kind': kind, 'bales': bales, 'unit': unit,
            'note': note, 'flag': flag, 'counted': counted,
            'pfrom': min(ps) if ps else None, 'pto': max(ps) if ps else None, 'depth': depth,
            'rows': rows_in_bay, 'nrows': nrows, 'two_sided': two_sided, 'r0': r0, 'c0': c0,
        })

    # Notes from the side of the map attach to that lot in this shed.
    for o in out:
        if o['lot'] in notes:
            o['flag'] = ' · '.join(x for x in [o['flag'], notes[o['lot']]] if x)

    # What sits between each lot and the runway (or the open side of a one-sided shed).
    open_side = OPEN_SIDE.get(shed)
    for o in out:
        o['front'] = None
        o['behind'] = []
        o['face'] = 'runway' if o['two_sided'] else (open_side[1] if open_side else '')
        o['via'] = None
        both_ends = shed.lower().startswith('hoop')
        if o['bay'] is None or o['pto'] is None or not (o['two_sided'] or open_side or both_ends):
            continue
        if both_ends:
            same = [x for x in out if x is not o and x['bay'] == o['bay'] and set(x['rows']) & set(o['rows']) and x['pfrom'] is not None]
            north = sorted([x for x in same if x['pto'] < o['pfrom']], key=lambda x: x['pfrom'])   # between it and position 1
            south = sorted([x for x in same if x['pfrom'] > o['pto']], key=lambda x: -x['pto'])   # between it and the last position
            cost = lambda lst: (len(lst), sum(x['bales'] or 0 for x in lst))
            best, via = (north, 'north end') if cost(north) <= cost(south) else (south, 'south end')
            o['behind'] = [{'lot': x['lot'], 'pfrom': x['pfrom'], 'pto': x['pto'], 'bales': x['bales']} for x in best]
            o['front'] = not best
            o['via'] = via
            o['face'] = 'both ends'
            continue
        blockers = [x for x in out if x is not o and x['bay'] == o['bay'] and x['side'] == o['side']
                    and set(x['rows']) & set(o['rows']) and x['pfrom'] is not None and x['pfrom'] > o['pto']]
        blockers.sort(key=lambda x: -x['pto'])
        o['behind'] = [{'lot': x['lot'], 'pfrom': x['pfrom'], 'pto': x['pto'], 'bales': x['bales']} for x in blockers]
        o['front'] = not blockers
    return out


def main(path, out_path, map_name):
    wb = openpyxl.load_workbook(path)
    rows = []
    for sheet in wb.sheetnames:
        shed = shed_name(sheet)
        if shed:
            rows.extend(parse_sheet(wb[sheet], shed))
    for i, r in enumerate(rows):
        r['id'] = str(i + 1)
        for k in ('side', 'two_sided', 'r0', 'c0'):
            r.pop(k, None)
    with open(out_path, 'w') as f:
        json.dump({'map': map_name, 'built': sys.argv[4] if len(sys.argv) > 4 else '', 'rows': rows}, f)
    print(len(rows), 'placements')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2], sys.argv[3])
