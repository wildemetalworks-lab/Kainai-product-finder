"""Builds maintenance/index.html from the KPI Dashboard workbook.

Usage: python3 tools/build_maintenance.py "<KPI Dashboard>.xlsx" <through YYYY-MM-DD> <password | --none>

With a password the data is encrypted in the page (AES-256-GCM, key from PBKDF2-SHA256),
the same way as the production dashboard.

Reads the "New Plant Data" and "Old Plant Data" downtime logs and the monthly
"... Report ..." sheets, and drops them into maintenance_template.html.
The KPIs are worked out in the page the same way the workbook does:
16 scheduled hours a calendar day, availability on full months, MTBF on
scheduled time through the "through" date, MTTR = downtime / events.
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


def main():
    src = sys.argv[1]
    through = sys.argv[2] if len(sys.argv) > 2 else dt.date.today().isoformat()
    password = sys.argv[3] if len(sys.argv) > 3 else '--none'
    wb = openpyxl.load_workbook(src, data_only=True)
    data = {
        'built': dt.date.today().isoformat(), 'through': through, 'source': os.path.basename(src),
        'plants': {'new': {'name': 'Steffany', 'long': 'Steffany (New Plant)', 'events': events(wb['New Plant Data'])},
                   'old': {'name': 'Sea Biscuit', 'long': 'Sea Biscuit (Old Plant)', 'events': events(wb['Old Plant Data'])}},
        'reports': [report(wb[n]) for n in wb.sheetnames if re.search(r'Report', n)],
    }
    first = min(e['date'] for p in data['plants'].values() for e in p['events'])
    data['start'] = first[:8] + '01'
    tpl = open(os.path.join(here, 'maintenance_template.html')).read()
    out = os.path.join(here, '..', 'maintenance', 'index.html')
    os.makedirs(os.path.dirname(out), exist_ok=True)
    payload = json.dumps(data)
    if password == '--none':
        blob = {'v': 0, 'data': data}
    else:
        salt, iv, it = os.urandom(16), os.urandom(12), 310000
        key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=it).derive(password.encode())
        ct = AESGCM(key).encrypt(iv, payload.encode(), None)  # ciphertext + tag, as WebCrypto expects
        b = lambda x: base64.b64encode(x).decode()
        blob = {'v': 1, 'iter': it, 'salt': b(salt), 'iv': b(iv), 'ct': b(ct)}
    open(out, 'w').write(tpl.replace('__BLOB__', json.dumps(blob).replace('<', '\\u003c')))
    print(f"{'NO PASSWORD' if password == '--none' else 'locked'}: wrote {out}: new {len(data['plants']['new']['events'])} events, old {len(data['plants']['old']['events'])} events, "
          f"{len(data['reports'])} reports, {data['start']} to {through}")


if __name__ == '__main__':
    main()
