"""Copies foremen's Shift Numbers (hub page /lots/ -> "Shift Lots" tab of the Kainai Reports sheet) into the
Plant Reports workbook (e.g. "2026 Plant Reports.xlsm" in Dropbox /John Wilde/7.0 Kainai Forage Daily Production Report/).

    python3 tools/plant_reports_write.py <Plant Reports.xlsm> <lots.json> <out.xlsm>

lots.json: a list of rows from the Shift Lots tab, as objects with these keys (extra keys are ignored):
  submitted (any sortable text, e.g. "12/29/2026 16:41:05"), id, date ("YYYY-MM-DD"), plant ("Steffany" | "Sea Biscuit"),
  shift ("Day" | "Night"), foreman, lot (1..8), ref, product, format, bigBales, finished, blocks, kg, avg, crew

For each date + plant + shift, only the newest submission counts (a foreman sending again replaces the earlier numbers).
Each lot goes on its own row of that shift's block on the day tab ("Dec 29,2026"):
  Ref # (E), Product ID (F), Format (G), Wrap block count -> blocks Pressed (H), or Mags pressed (I) for Big Bale Mag,
  Big Bales (K), Finished bale count -> Gen counter (P), SAW Kg = kg / finished (Q), Lot weight -> STW Kg (R).
  MT pressed (S) is the sheet's own formula. The foreman's name goes in B of the first row and the crew below it, only where blank.
Safety: a block that already has lot numbers typed in by hand is left alone (reported as a conflict), unless they match.
The workbook is edited at the XML level, so macros (vbaProject.bin), validation lists and formulas are kept.
Steffany = Plant 2, Sea Biscuit = Plant 1. Night shifts go on the tab of the date the shift started.
"""
import html, json, re, sys, zipfile, datetime as dt
from xml.sax.saxutils import escape

COLS = ['E', 'F', 'G', 'H', 'I', 'K', 'P', 'Q', 'R']
LETTERS = lambda c: sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(c)))


def tab_name(date):
    d = dt.date.fromisoformat(date)
    return f"{d.strftime('%b')} {d.day:02d},{d.year}"


def newest(rows):
    by = {}
    for r in rows:
        k = (r['date'], r['plant'], r['shift'])
        by.setdefault(k, []).append(r)
    out = {}
    for k, rs in by.items():
        last = max(rs, key=lambda r: (str(r.get('submitted', '')), str(r.get('id', ''))))
        pick = [r for r in rs if r.get('id') == last.get('id')] if last.get('id') else [last]
        out[k] = sorted(pick, key=lambda r: int(r.get('lot') or 0))
    return out


class Sheet:
    def __init__(self, xml):
        self.x = xml

    def cell(self, ref):
        # A cell is either self-closing (<c r="E21" s="5"/>) or has a body ending in </c>.
        m = re.search(r'<c r="%s"(?=[\s/>])[^>]*>' % ref, self.x)
        if not m:
            return None
        if m.group(0).endswith('/>'):
            return m
        return re.compile(r'<c r="%s"(?=[\s/>])[^>]*>.*?</c>' % ref, re.S).match(self.x, m.start())

    def value(self, ref, shared):
        m = self.cell(ref)
        if not m:
            return None
        c = m.group(0)
        if '<f' in c and '<v>' not in c:
            return None
        v = re.search(r'<v>(.*?)</v>', c, re.S)
        t = re.search(r'<t[^>]*>(.*?)</t>', c, re.S)
        if 't="s"' in c and v:
            return html.unescape(shared[int(v.group(1))])
        if t:
            return html.unescape(t.group(1))
        return html.unescape(v.group(1)) if v else None

    def set(self, ref, val):
        col, row = re.match(r'([A-Z]+)(\d+)', ref).groups()
        m = self.cell(ref)
        style = ''
        if m:
            s = re.search(r'\ss="(\d+)"', m.group(0).split('>')[0])
            style = f' s="{s.group(1)}"' if s else ''
        if isinstance(val, (int, float)):
            new = f'<c r="{ref}"{style}><v>{val:g}</v></c>' if isinstance(val, float) else f'<c r="{ref}"{style}><v>{val}</v></c>'
        else:
            new = f'<c r="{ref}"{style} t="inlineStr"><is><t xml:space="preserve">{escape(str(val))}</t></is></c>'
        if m:
            self.x = self.x[:m.start()] + new + self.x[m.end():]
            return
        rs = re.search(r'<row r="%s"(?=[\s/>])[^>]*>' % row, self.x)
        if not rs:
            raise ValueError(f'row {row} missing')
        if rs.group(0).endswith('/>'):
            rm = rs
            self.x = self.x[:rm.start()] + rm.group(0)[:-2] + '>' + new + '</row>' + self.x[rm.end():]
            return
        inner_start = rs.end()
        inner_end = self.x.index('</row>', inner_start)
        inner = self.x[inner_start:inner_end]
        pos = inner_end
        for c in re.finditer(r'<c r="([A-Z]+)%s"' % row, inner):
            if LETTERS(c.group(1)) > LETTERS(col):
                pos = inner_start + c.start()
                break
        self.x = self.x[:pos] + new + self.x[pos:]

    def mt_cache(self, ref, val):
        # Keep the S column formula but give it a fresh cached value.
        m = self.cell(ref)
        if m and '<f' in m.group(0):
            c = re.sub(r'<v>.*?</v>', '', m.group(0))
            c = c.replace('</c>', f'<v>{val:g}</v></c>') if '</c>' in c else c
            self.x = self.x[:m.start()] + c + self.x[m.end():]


def main():
    src, lots_path, out = sys.argv[1:4]
    rows = json.load(open(lots_path))
    z = zipfile.ZipFile(src)
    names = z.namelist()
    wbx = z.read('xl/workbook.xml').decode()
    rels = z.read('xl/_rels/workbook.xml.rels').decode()
    sheets = {n: rid for n, rid in re.findall(r'<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wbx)}
    target = {}
    for n, rid in sheets.items():
        rel = re.search(r'<Relationship [^>]*Id="%s"[^>]*/>' % rid, rels).group(0)
        t = re.search(r'Target="([^"]+)"', rel).group(1)
        target[n] = t.lstrip('/') if t.startswith('/xl/') else 'xl/' + t
    shared = []
    if 'xl/sharedStrings.xml' in names:
        ss = z.read('xl/sharedStrings.xml').decode()
        for si in re.findall(r'<si>(.*?)</si>', ss, re.S):
            shared.append(''.join(re.findall(r'<t[^>]*>(.*?)</t>', si, re.S)))
    edited, report = {}, []
    for (date, plant, shift), lots in sorted(newest(rows).items()):
        tab = tab_name(date)
        label = f'{date} {plant} {shift}'
        if tab not in target:
            report.append(f'SKIP {label}: no tab "{tab}" in the workbook')
            continue
        path = target[tab]
        sh = edited.get(path) or Sheet(z.read(path).decode())
        n = 2 if plant.lower().startswith('stef') else 1
        head = None
        for r in range(1, 80):
            v = sh.value(f'A{r}', shared)
            if v and re.match(rf'\s*Plant\s*{n}\s+{shift}', v, re.I):
                head = r
                break
        if not head:
            report.append(f'SKIP {label}: no "Plant {n} {shift}" block on {tab}')
            continue
        if len(lots) > 8:
            report.append(f'NOTE {label}: {len(lots)} lots sent, only the first 8 fit')
            lots = lots[:8]
        want = {}
        for i, l in enumerate(lots):
            r = head + 1 + i
            fin, kg = l.get('finished'), l.get('kg')
            mag = 'mag' in str(l.get('format', '')).lower()
            vals = {'E': l.get('ref') or None, 'F': l.get('product') or None, 'G': l.get('format') or None,
                    'H': None if mag else l.get('blocks'), 'I': l.get('blocks') if mag else None, 'K': l.get('bigBales'),
                    'P': fin, 'Q': round(kg / fin, 1) if kg and fin else None, 'R': kg}
            for c, v in vals.items():
                if v not in (None, ''):
                    want[f'{c}{r}'] = v
        have = {}
        for r in range(head + 1, head + 9):
            for c in COLS:
                v = sh.value(f'{c}{r}', shared)
                if v not in (None, ''):
                    have[f'{c}{r}'] = v

        def same(a, b):
            try:
                return abs(float(a) - float(b)) < 0.06
            except (TypeError, ValueError):
                return str(a).strip().lower() == str(b).strip().lower()
        if have:
            if set(have) == set(want) and all(same(have[k], want[k]) for k in want):
                report.append(f'OK   {label}: already in Plant Reports')
            else:
                report.append(f'CONFLICT {label}: the block already has numbers typed in, left as is ({len(have)} cells)')
            continue
        for ref, v in want.items():
            sh.set(ref, v)
        for i, l in enumerate(lots):
            if l.get('kg'):
                sh.mt_cache(f'S{head + 1 + i}', round(l['kg'] / 1000, 4))
        if l0 := (lots[0].get('foreman') or '').strip():
            if not sh.value(f'B{head + 1}', shared):
                sh.set(f'B{head + 1}', l0)
        crew = [c.strip() for c in str(lots[0].get('crew') or '').split(',') if c.strip()]
        for j, name in enumerate(crew[:8]):
            if not sh.value(f'B{head + 2 + j}', shared):
                sh.set(f'B{head + 2 + j}', name)
        edited[path] = sh
        mt = sum(l.get('kg') or 0 for l in lots) / 1000
        report.append(f'WROTE {label}: {len(lots)} lot(s), {mt:.3f} MT -> {tab} rows {head + 1}-{head + len(lots)}')
    # write the package
    if edited:
        wbx2 = re.sub(r'<calcPr([^>]*?)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="[^"]*"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wbx)
        if '<calcPr' not in wbx2:
            wbx2 = wbx2.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>')
        drop = {'xl/calcChain.xml'}
        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as o:
            for item in z.infolist():
                n = item.filename
                if n in drop:
                    continue
                data = z.read(n)
                if n == 'xl/workbook.xml':
                    data = wbx2.encode()
                elif n in edited:
                    data = edited[n].x.encode()
                elif n == '[Content_Types].xml':
                    data = re.sub(r'<Override [^>]*PartName="/xl/calcChain.xml"[^>]*/>', '', data.decode()).encode()
                elif n == 'xl/_rels/workbook.xml.rels':
                    data = re.sub(r'<Relationship [^>]*Target="[^"]*calcChain.xml"[^>]*/>', '', data.decode()).encode()
                o.writestr(item, data)
    print('\n'.join(report) if report else 'nothing to write')
    print('changed' if edited else 'unchanged')


if __name__ == '__main__':
    main()
