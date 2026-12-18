"""Builds attendance/index.html from tools/attendance_template.html.

    python3 tools/build_attendance.py --password '<password>'

The Apps Script address is encrypted with the password (AES-256-GCM, key from PBKDF2-SHA256), so the page
can't send anything until it is unlocked. The password is also what the script checks (script property
ATTENDANCE_PIN), so set that property to the same value. Never write the password into the repo.
"""
import argparse, base64, json, os
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

ENDPOINT = 'https://script.google.com/macros/s/AKfycbzthq2Ca3vneK05pNoo3Qg6BYKY12eujgHsz2W_qFhxrdeIaHmEgSWeuAThzcu_LlUB_g/exec'
here = os.path.dirname(os.path.abspath(__file__))
ap = argparse.ArgumentParser(); ap.add_argument('--password', required=True); o = ap.parse_args()
salt, iv, it = os.urandom(16), os.urandom(12), 310000
key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=it).derive(o.password.encode())
ct = AESGCM(key).encrypt(iv, json.dumps({'endpoint': ENDPOINT}).encode(), None)
b = lambda x: base64.b64encode(x).decode()
blob = {'v': 1, 'iter': it, 'salt': b(salt), 'iv': b(iv), 'ct': b(ct)}
tpl = open(os.path.join(here, 'attendance_template.html')).read()
out = os.path.join(here, '..', 'attendance', 'index.html')
open(out, 'w').write(tpl.replace('__BLOB__', json.dumps(blob)))
print('locked: wrote', os.path.normpath(out))
