"""One-command daily rebuild of the Product Finder and Production Dashboard.

    python3 tools/update.py --map "LIVE - KFLP Updated Shed Maps.xlsx" --date 2026-12-11 \
        --press "2026-M12-D10 Pressing Report.xlsx" --password '<dashboard password>'

  --map       the LIVE shed map workbook (Dropbox: /John Wilde/Inventory/LIVE - KFLP Updated Shed Maps.xlsx)
  --date      the map's date (its last update), used for the map name "LIVE map of <Mon D, YYYY>"
  --press     newest Pressing Report (production numbers come ONLY from here)
  --password  dashboard lock password, or --none

Then run tools/stamp.py and commit. The Finder banner shows only the map name: never add shed count dates.
"""
import argparse, datetime as dt, json, os, subprocess, sys, tempfile

here = os.path.dirname(os.path.abspath(__file__))
root = os.path.dirname(here)
ap = argparse.ArgumentParser()
ap.add_argument('--map', required=True)
ap.add_argument('--date', required=True)
ap.add_argument('--press', required=True)
g = ap.add_mutually_exclusive_group(required=True)
g.add_argument('--password')
g.add_argument('--none', action='store_true')
o = ap.parse_args()

d = dt.date.fromisoformat(o.date)
name = f'LIVE map of {d:%b} {d.day}, {d.year}'
tmp = tempfile.mkdtemp()
data, shifts = os.path.join(tmp, 'data.json'), os.path.join(tmp, 'shifts.json')

run = lambda *a: subprocess.run(a, check=True)
run(sys.executable, os.path.join(here, 'parse_xlsx.py'), o.map, data, name, dt.date.today().isoformat())
tpl = open(os.path.join(here, 'template.html')).read()
blob = open(data).read().replace('</', '<\\/')
open(os.path.join(root, 'finder', 'index.html'), 'w').write(tpl.replace('__DATA__', blob))
print('finder:', name, '-', len(json.load(open(data))['rows']), 'lots')

run(sys.executable, os.path.join(here, 'press_loader.py'), o.press, shifts)
run('node', os.path.join(here, 'build_dashboard.js'), shifts, data, '--none' if o.none else o.password)
