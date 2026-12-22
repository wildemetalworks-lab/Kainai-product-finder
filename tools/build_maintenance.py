"""Builds maintenance/index.html from the Pressing Report downtime tabs and the KPI Dashboard workbook.

Usage:
  python3 tools/build_maintenance.py --press "<Pressing Report>.xlsx" [--kpi "<KPI Dashboard>.xlsx"]
         [--kpi-through YYYY-MM-DD] [--through YYYY-MM-DD] (--password PW | --none)

Sources, in order of authority:
  1. KPI Dashboard (the maintenance report): its "New Plant Data" / "Old Plant Data" logs are
     used for every date up to the end of the report (the last event date in the workbook,
     or --kpi-through). Its monthly "... Report ..." sheets are shown as written.
  2. Pressing Report: the "Downtime Report Steffeny" / "Downtime Report Sea Biscuit" tabs fill
     in every date after that. Only equipment stops are taken (Main Cause "Mechanical Failures"
     or "Mechanical Issues Crew could Mitagate", more than 0 minutes), which is what the
     maintenance report tracks. Product, staffing, weather and crew-handling stops are left out.
When a newer maintenance report comes in, rebuild with it and it supersedes the Pressing
Report rows for the dates it covers.

Scheduled time (worked out in the page): 16 hours a scheduled day. Steffany runs two shifts
7 days a week; Sea Biscuit runs two shifts Monday to Friday.

With a password the data is encrypted in the page (AES-256-GCM, key from PBKDF2-SHA256),
the same way as the production dashboard.
"""
import datetime as dt
import json
import os
import re
import sys

import base64

import openpyxl
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

MON = {m: i for i, m in enumerate(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], 1)}
here = os.path.dirname(os.path.abspath(__file__))


def num(v):
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str) and re.fullmatch(r'-?\d+(\.\d+)?', v.strip()):
        f = float(v)
        return int(f) if f.is_integer() else f
    return v


def clean(v):
    v = num(v)
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, str):
        v = v.strip()
        if re.fullmatch(r'\d{4}-\d\d-\d\d 00:00:00', v):
            return v[:10]
    return v


def events(ws):
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        y, m, d, t, sh, ln, mins, area, kind, desc, rep = (list(r) + [None] * 11)[:11]
        if not (y and m and d and mins):
            continue
        out.append({'date': f'{int(y)}-{MON[str(m).strip()[:3]]:02d}-{int(d):02d}', 'time': (t or '').strip(), 'shift': (sh or '').strip(),
                    'len': num(ln), 'min': num(mins), 'area': (area or '').strip(), 'kind': (kind or '').strip(),
                    'desc': (desc or '').strip(), 'repair': (rep or '').strip()})
    return out


def report(ws):
    rows = []
    for r in ws.iter_rows(values_only=True):
        v = [clean(c) for c in r if c not in (None, '')]
        if v:
            rows.append(v)
    # Drop the event log section (the page has its own log) and the source line.
    cut = next((i for i, r in enumerate(rows) if isinstance(r[0], str) and re.match(r'^\d\d \|.*EVENT LOG', r[0])), None)
    if cut is not None:
        rows = rows[:cut]
    plant = 'old' if rows and rows[0][0].upper().startswith('OLD') else 'new'
    return {'sheet': ws.title, 'plant': plant, 'title': rows[0][0] if rows else ws.title, 'rows': rows[1:]}


MECH = ('mechanical failures', 'mechanical issues crew could mitagate', 'mechanical issues crew could mitigate')


LAST_ROW_DATE = []


def press_events(ws):
    out = []
    for r in ws.iter_rows(values_only=True):
        r = (list(r) + [None] * 16)[:16]
        d, sh, t, _dt, rep_by, _mi, area, cause, issue, repair, down = r[:11]
        who = r[14]
        if isinstance(d, dt.datetime):
            LAST_ROW_DATE.append(d.date().isoformat())
        if not isinstance(d, dt.datetime) or not isinstance(down, (dt.time, dt.datetime)):
            continue
        mins = down.hour * 60 + down.minute
        if mins <= 0 or str(cause or '').strip().lower() not in MECH:
            continue
        rp = str(repair or '').strip()
        if who and str(who).strip():
            rp = (rp + ' ' if rp else '') + f'({str(who).strip()})'
        out.append({'date': d.date().isoformat(), 'time': str(t or '').strip().lower(), 'shift': str(sh or '').strip(),
                    'len': None, 'min': mins, 'area': str(area or '').strip(), 'kind': 'Unplanned',
                    'desc': str(issue or '').strip(), 'repair': rp, 'src': 'pr'})
    return out


# Same person written different ways in "Who Repaired". Empty for now: John (Dec 22) wants "Randy",
# "Randy G" and "Randy C" kept as three separate names.
MECHANIC_ALIAS = {}


def repair_log(ws, plant):
    """Every downtime entry with a name in "Who Repaired", for the mechanic repair leaderboard.
    One line per person named; a repair done by two people counts for each of them.
    Entries with no name in "Who Repaired" are left out."""
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        r = (list(r) + [None] * 16)[:16]
        d, cause, down, who = r[0], r[7], r[10], r[14]
        if not isinstance(d, dt.datetime):
            continue
        names = [n for n in re.split(r'\s*(?:/|,|&|\band\b|\+)\s*', str(who or '').strip()) if n]
        if not names:
            continue
        names = [' '.join(w[:1].upper() + w[1:] for w in n.split()) for n in names]
        names = list(dict.fromkeys(MECHANIC_ALIAS.get(n, n) for n in names))
        mins = down.hour * 60 + down.minute if isinstance(down, (dt.time, dt.datetime)) else 0
        mech = 1 if str(cause or '').strip().lower() in MECH else 0
        for n in names:
            out.append([d.date().isoformat(), plant, n, len(names), mech, mins])
    return out


def main():
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument('--press', required=True)
    ap.add_argument('--kpi')
    ap.add_argument('--kpi-through')
    ap.add_argument('--through')
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument('--password')
    g.add_argument('--none', action='store_true')
    o = ap.parse_args()
    pw = openpyxl.load_workbook(o.press, read_only=True, data_only=True)
    press = {'new': press_events(pw['Downtime Report Steffeny']), 'old': press_events(pw['Downtime Report Sea Biscuit'])}
    rlog = repair_log(pw['Downtime Report Steffeny'], 'new') + repair_log(pw['Downtime Report Sea Biscuit'], 'old')
    kpi = {'new': [], 'old': []}
    reports, kpi_from, kpi_through = [], None, None
    if o.kpi:
        wb = openpyxl.load_workbook(o.kpi, data_only=True)
        kpi = {'new': events(wb['New Plant Data']), 'old': events(wb['Old Plant Data'])}
        for k in kpi.values():
            for e in k:
                e['src'] = 'kpi'
        reports = [report(wb[n]) for n in wb.sheetnames if re.search(r'Report', n)]
        kpi_through = o.kpi_through or max(e['date'] for k in kpi.values() for e in k)
        kpi_from = min(e['date'] for k in kpi.values() for e in k)[:8] + '01'
    through = o.through or max(LAST_ROW_DATE)
    plants = {}
    for k, name, long in (('new', 'Steffany', 'Steffany (New Plant)'), ('old', 'Sea Biscuit', 'Sea Biscuit (Old Plant)')):
        # The maintenance report wins for the months it covers; the Pressing Report fills in before and after.
        covered = lambda d: kpi_through is not None and kpi_from <= d <= kpi_through
        ev = [e for e in kpi[k] if covered(e['date'])] + [e for e in press[k] if not covered(e['date'])]
        ev.sort(key=lambda e: e['date'])
        plants[k] = {'name': name, 'long': long, 'events': ev}
    src = 'Pressing Report downtime tabs'
    if kpi_through:
        f, t = dt.date.fromisoformat(kpi_from), dt.date.fromisoformat(kpi_through)
        src = f'maintenance report for {f:%b %-d} to {t:%b %-d}, Pressing Report downtime tabs for other dates'
    data = {'built': dt.date.today().isoformat(), 'through': through, 'source': src, 'kpi_through': kpi_through,
            'plants': plants, 'reports': reports, 'repairs': rlog}
    first = min(e['date'] for p in plants.values() for e in p['events'])
    data['start'] = first[:8] + '01'
    tpl = open(os.path.join(here, 'maintenance_template.html')).read()
    out = os.path.join(here, '..', 'maintenance', 'index.html')
    os.makedirs(os.path.dirname(out), exist_ok=True)
    payload = json.dumps(data)
    if o.none:
        blob = {'v': 0, 'data': data}
    else:
        salt, iv, it = os.urandom(16), os.urandom(12), 310000
        key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=it).derive(o.password.encode())
        ct = AESGCM(key).encrypt(iv, payload.encode(), None)  # ciphertext + tag, as WebCrypto expects
        b = lambda x: base64.b64encode(x).decode()
        blob = {'v': 1, 'iter': it, 'salt': b(salt), 'iv': b(iv), 'ct': b(ct)}
    open(out, 'w').write(tpl.replace('__BLOB__', json.dumps(blob).replace('<', '\\u003c')))
    cnt = lambda k, s: sum(1 for e in plants[k]['events'] if e['src'] == s)
    print(f"{'NO PASSWORD' if o.none else 'locked'}: wrote {out}; source: {src}; {data['start']} to {through}\n"
          f"  new: {cnt('new', 'kpi')} from report + {cnt('new', 'pr')} from pressing; old: {cnt('old', 'kpi')} + {cnt('old', 'pr')}; {len(reports)} reports")


if __name__ == '__main__':
    main()
