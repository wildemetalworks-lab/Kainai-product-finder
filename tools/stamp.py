"""Stamps every page with a build id and writes version.json.

Each page carries a tiny script (marked kf-fresh) that checks version.json with no caching.
If the site has been rebuilt since the copy a phone has cached, the page reloads itself
with ?v=<build>, so people see updates without clearing their browser.
Run after any rebuild, before committing:  python3 tools/stamp.py
"""
import datetime as dt, json, os, re

root = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')
build = dt.datetime.now(dt.timezone.utc).strftime('%Y%m%d%H%M%S')
SNIP = ("<script data-kf-fresh>(function(){var B='%s';try{fetch(location.pathname.split('/').slice(0,2).join('/')+'/version.json?t='+Date.now(),{cache:'no-store'})"
        ".then(function(r){return r.json()}).then(function(v){if(v.build&&v.build!==B){var u=new URL(location.href);if(u.searchParams.get('v')===v.build)return;"
        "u.searchParams.set('v',v.build);location.replace(u.toString());}}).catch(function(){});}catch(e){}})();</script>")
pages = ['index.html', 'finder/index.html', 'checklist/index.html', 'dashboard/index.html', 'maintenance/index.html', 'events/index.html', 'attendance/index.html', 'lots/index.html',
         'tools/template.html', 'tools/dashboard_template.html', 'tools/maintenance_template.html', 'tools/attendance_template.html', 'tools/lots_template.html']
for p in pages:
    f = os.path.join(root, p)
    if not os.path.exists(f):
        continue
    s = open(f).read()
    tag = SNIP % build
    if 'data-kf-fresh' in s:
        s = re.sub(r'<script data-kf-fresh>.*?</script>', lambda m: tag, s, count=1, flags=re.S)
    else:
        s = s.replace('</head>', tag + '\n</head>', 1)
    open(f, 'w').write(s)
json.dump({'build': build}, open(os.path.join(root, 'version.json'), 'w'))
print('build', build)
