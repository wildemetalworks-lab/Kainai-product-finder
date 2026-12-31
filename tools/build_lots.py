"""Builds lots/index.html (Shift Numbers) from tools/lots_template.html.

    python3 tools/build_lots.py

No password: foremen open it straight from the hub. The Apps Script saves 'lots' posts without a PIN.
"""
import os
ENDPOINT = 'https://script.google.com/macros/s/AKfycbzthq2Ca3vneK05pNoo3Qg6BYKY12eujgHsz2W_qFhxrdeIaHmEgSWeuAThzcu_LlUB_g/exec'
here = os.path.dirname(os.path.abspath(__file__))
tpl = open(os.path.join(here, 'lots_template.html')).read()
out = os.path.join(here, '..', 'lots', 'index.html')
open(out, 'w').write(tpl.replace('__ENDPOINT__', ENDPOINT))
print('wrote', os.path.normpath(out))
