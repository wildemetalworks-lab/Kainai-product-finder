"""Keep the KPI Dashboard (maintenance) workbook current and in the Kainai look.

    python3 tools/kpi_update.py "KPI Dashboard.xlsx" "<newest Pressing Report>.xlsx" out.xlsx

1. Theme: recolours the workbook (theme accents, chart colours, header fills) to the Kainai palette.
   Safe to run again; colours already changed stay as they are.
2. Data: adds equipment-downtime events from the Pressing Report's two downtime tabs
   (Main Cause "Mechanical Failures" / "Mechanical Issues Crew could Mitagate", > 0 min) to
   "New Plant Data" / "Old Plant Data", for dates after the maintenance report's own end (Dec 2, 2026).
   Rows already in the table (same date, time, area and minutes) are skipped, so it can run daily.
   Rows are written into the spare table rows; the script stops if a table is full.
3. Sets the workbook to recalculate fully when opened, so every formula and chart picks up the new rows.
Edits the XML directly so all charts, tables and formulas are kept.
"""
import datetime as dt, os, re, sys, zipfile
from xml.sax.saxutils import escape

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from build_maintenance import press_events

MAINT_END = '2026-12-02'   # last day covered by the maintenance team's own report

# Office defaults -> Kainai palette
THEME = {'dk2': '17241F', 'lt2': 'EEF4F2', 'accent1': '276B5F', 'accent2': 'E0A33A', 'accent3': '85C883',
         'accent4': '1D5248', 'accent5': 'B3412F', 'accent6': '9AA8A3', 'hlink': '276B5F', 'folHlink': '5E7F78'}
RECOLOR = {'4472C4': '276B5F', 'ED7D31': 'E0A33A', '1F4E78': '1D5248', 'FFD700': 'E0A33A',
           '156082': '276B5F', 'E97132': 'E0A33A', '0F9ED5': '5E7F78',
           'D9EAF7': 'DCEFEA', 'EEF4F8': 'EEF4F2', 'F0F4F8': 'F1F6F4', 'D9E7F2': 'DCEFEA', 'E2F0D9': 'E6F2E2', 'F6FCF3': 'F4F9F2'}

src, press, out = sys.argv[1:4]
Z = zipfile.ZipFile(src)
files = {n: Z.read(n) for n in Z.namelist()}
txt = lambda n: files[n].decode('utf-8')

# ---------- 1. theme
th = txt('xl/theme/theme1.xml')
for k, v in THEME.items():
    th = re.sub(r'(<a:%s>)<a:(?:srgbClr|sysClr)[^>]*/>(</a:%s>)' % (k, k), r'\g<1><a:srgbClr val="%s"/>\g<2>' % v, th)
files['xl/theme/theme1.xml'] = th.encode()
def recolor(s):
    for a, b in RECOLOR.items():
        s = re.sub(r'(srgbClr val="|rgb="FF)%s"' % a, r'\g<1>%s"' % b, s, flags=re.I)
    return s
for n in list(files):
    if re.match(r'xl/(charts/chart\d+|styles|charts/colors\d+)\.xml$', n):
        files[n] = recolor(txt(n)).encode()

# ---------- 2. data
wb = txt('xl/workbook.xml')
rels = txt('xl/_rels/workbook.xml.rels')
def part(name):
    rid = re.search(r'<sheet name="%s"[^>]*r:id="(rId\d+)"' % re.escape(name), wb).group(1)
    t = re.search(r'<Relationship [^>]*Id="%s"[^>]*/>' % rid, rels).group(0)
    tgt = re.search(r'Target="([^"]+)"', t).group(1)
    return tgt[1:] if tgt.startswith('/') else 'xl/' + tgt

def ampm(t):
    m = re.match(r'\s*(\d{1,2}):?(\d{2})?\s*([ap])\.?m', t or '', re.I)
    if not m: return t or ''
    h, mi, ap = m.group(1), m.group(2) or '00', m.group(3).lower()
    return f'{int(h)}{"" if mi == "00" else ":" + mi}{ap}m'

def key(d, time, area, mins):
    return (d, ampm(str(time)).lower(), str(area or '').strip().lower(), int(round(float(mins or 0))))

pwb = openpyxl.load_workbook(press, read_only=True, data_only=True)
kwb = openpyxl.load_workbook(src, read_only=True, data_only=True)
MON = {m: i for i, m in enumerate(['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], 1)}
added = {}
for sheet, ptab in (('New Plant Data', 'Downtime Report Steffeny'), ('Old Plant Data', 'Downtime Report Sea Biscuit')):
    have = set()
    for r in kwb[sheet].iter_rows(min_row=2, values_only=True):
        if r[1] and r[2] and r[6]:
            d = dt.date(int(r[0]), MON[str(r[1])[:3]], int(r[2])).isoformat()
            have.add(key(d, r[3], r[7], r[6]))
    new = [e for e in press_events(pwb[ptab]) if e['date'] > MAINT_END and key(e['date'], e['time'], e['area'], e['min']) not in have]
    new.sort(key=lambda e: e['date'])
    p = part(sheet)
    x = txt(p)
    rows = re.findall(r'<row r="(\d+)"[^>]*>(.*?)</row>', x, re.S)
    free = [int(r) for r, b in rows if int(r) > 1 and not re.search(r'<c r="G%s"[^>]*>(?:<f>[^<]*</f>)?<v>' % r, b) and not re.search(r'<c r="B%s"[^>]*>(?:<f>[^<]*</f>)?<v>' % r, b)]
    if len(new) > len(free):
        sys.exit(f'{sheet}: {len(new)} new events but only {len(free)} spare table rows; extend the table first')
    for e, r in zip(new, free):
        d = dt.date.fromisoformat(e['date'])
        vals = [('A', d.year, 'n'), ('B', d.strftime('%b'), 's'), ('C', d.day, 'n'), ('D', ampm(e['time']), 's'),
                ('E', 'Night' if e['shift'].lower().startswith('n') else 'Day', 's'), ('F', 8, 'n'), ('G', e['min'], 'n'),
                ('H', e['area'], 's'), ('I', 'Unplanned', 's'), ('J', e['desc'], 's'), ('K', e['repair'], 's')]
        old = re.search(r'<row r="%d"[^>]*>.*?</row>' % r, x, re.S).group(0)
        head = re.match(r'<row [^>]*>', old).group(0)
        cells = []
        for col, v, kind in vals:
            sm = re.search(r'<c r="%s%d"([^>]*?)\s*/?>' % (col, r), old)
            s = re.search(r'\ss="\d+"', sm.group(1)).group(0) if sm and re.search(r'\ss="\d+"', sm.group(1)) else ''
            if kind == 'n':
                cells.append(f'<c r="{col}{r}"{s}><v>{v}</v></c>')
            elif v:
                cells.append(f'<c r="{col}{r}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>')
            elif s:
                cells.append(f'<c r="{col}{r}"{s}/>')
        x = x.replace(old, head + ''.join(cells) + '</row>')
    files[p] = x.encode()
    added[sheet] = new

# ---------- 3. recalc on open
wb = re.sub(r'<calcPr([^>]*?)\s*/>', lambda m: '<calcPr' + re.sub(r'\s+fullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb)
files['xl/workbook.xml'] = wb.encode()
files.pop('xl/calcChain.xml', None)
ct = re.sub(r'<Override PartName="/xl/calcChain.xml"[^>]*/>', '', txt('[Content_Types].xml'))
files['[Content_Types].xml'] = ct.encode()
files['xl/_rels/workbook.xml.rels'] = re.sub(r'<Relationship [^>]*Target="calcChain.xml"/>', '', txt('xl/_rels/workbook.xml.rels')).encode()

with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in Z.infolist():
        if it.filename in files:
            zo.writestr(it, files[it.filename])
for s, ev in added.items():
    print(f'{s}: +{len(ev)} event(s)', ', '.join(f"{e['date'][5:]} {e['area']} {e['min']}m" for e in ev))
print('wrote', out)
