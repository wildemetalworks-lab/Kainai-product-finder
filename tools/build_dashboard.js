// Builds dashboard/index.html: production data from 2026 Plant Reports + shed totals from the
// Product Finder data, encrypted with a password (AES-GCM, key from PBKDF2-SHA256).
// Usage: node tools/build_dashboard.js <plantreports.txt> <finder-data.json> <password> [out.html]
// plantreports.txt = the text Dropbox returns for "2026 Plant Reports.xlsm".
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const {loadShifts} = require('./loaders.js');

const [, , reportTxt, finderJson, password, outArg] = process.argv;
if (!reportTxt || !finderJson || !password) {
  console.error('usage: node tools/build_dashboard.js <plantreports.txt> <finder-data.json> <password> [out.html]');
  process.exit(1);
}
const out = outArg || path.join(__dirname, '..', 'dashboard', 'index.html');

const {rows} = loadShifts({answer: fs.readFileSync(reportTxt, 'utf8')});
// Compact rows: [date, plant 1|2, 'D'|'N', mt, crew, hcut, fcut, bbmag, bbraw, products, note]
const shifts = rows.map((r) => [r.date, r.plant === 'Plant 1' ? 1 : 2, r.shift[0], r.mt, r.crew,
  r.hcut_mt, r.fcut_mt, r.bbmag_mt, r.bbraw_mt, r.products, r.note.replace(/\s{2,}/g, ' ').trim()]);
const through = rows.filter((r) => r.mt > 0).map((r) => r.date).sort().at(-1);

const finder = JSON.parse(fs.readFileSync(finderJson, 'utf8'));
const shedMap = new Map();
for (const r of finder.rows) {
  const name = r.shed.replace('Hoop shed ', 'Hoop ');
  if (!shedMap.has(name)) shedMap.set(name, {shed: name, bales: 0, lots: new Set(), other: 0});
  const s = shedMap.get(name);
  if (r.kind === 'lot') { s.bales += r.bales || 0; s.lots.add(r.lot); } else s.other += r.bales || 0;
}
const sheds = [...shedMap.values()].map((s) => ({shed: s.shed, bales: s.bales, lots: s.lots.size, other: s.other}));

const payload = JSON.stringify({built: new Date().toISOString().slice(0, 10), through, map: finder.map, shifts, sheds});
// Password "--none" = no lock: the data goes into the page as plain JSON and anyone with the link can read it.
let blob;
if (password === '--none') blob = {v: 0, data: JSON.parse(payload)};
else {
  const salt = crypto.randomBytes(16), iv = crypto.randomBytes(12), iter = 310000;
  const key = crypto.pbkdf2Sync(password, salt, iter, 32, 'sha256');
  const c = crypto.createCipheriv('aes-256-gcm', key, iv);
  const ct = Buffer.concat([c.update(payload, 'utf8'), c.final(), c.getAuthTag()]);
  blob = {v: 1, iter, salt: salt.toString('base64'), iv: iv.toString('base64'), ct: ct.toString('base64')};
}

const tpl0 = fs.readFileSync(path.join(__dirname, 'dashboard_template.html'), 'utf8');
fs.writeFileSync(out, tpl0.replace('__BLOB__', () => JSON.stringify(blob).replace(/</g, '\\u003c')));
console.log(`${blob.v ? 'locked' : 'NO PASSWORD'}: wrote ${out}: ${rows.length} shift rows through ${through}, ${sheds.length} sheds, ${(payload.length / 1024).toFixed(0)} KB data`);
