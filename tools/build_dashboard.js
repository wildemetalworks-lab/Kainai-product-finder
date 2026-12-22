// Builds dashboard/index.html: production from the Pressing Report (or the old Plant Reports text) + shed totals from the
// Product Finder data, encrypted with a password (AES-GCM, key from PBKDF2-SHA256).
// Usage: node tools/build_dashboard.js <shifts.json | plantreports.txt> <finder-data.json> <password | --none> [out.html]
// shifts.json = python3 tools/press_loader.py "<Pressing Report>.xlsx" shifts.json  (production comes from the Pressing Report).
// Shed MT and inventory come from the Finder's data.json (the LIVE shed map) only.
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

// Production source: a .json from press_loader.py (the daily Pressing Report, the source from Dec 2026 on),
// or the Dropbox text of "2026 Plant Reports.xlsm" (the old source).
const fromPress = reportTxt.endsWith('.json');
const rows = fromPress ? JSON.parse(fs.readFileSync(reportTxt, 'utf8')) : loadShifts({answer: fs.readFileSync(reportTxt, 'utf8')}).rows;
const source = fromPress ? 'the Pressing Report' : '2026 Plant Reports';
// Compact rows: [date, plant 1|2, 'D'|'N', mt, crew, hcut, fcut, bbmag, bbraw, products, note, foreman]
const shifts = rows.map((r) => [r.date, r.plant === 'Plant 1' ? 1 : 2, r.shift[0], r.mt, r.crew,
  r.hcut_mt, r.fcut_mt, r.bbmag_mt, r.bbraw_mt, r.products, (r.note || '').replace(/\s{2,}/g, ' ').trim(), r.foreman || '']);
const through = rows.filter((r) => r.mt > 0).map((r) => r.date).sort().at(-1);

const finder = JSON.parse(fs.readFileSync(finderJson, 'utf8'));
// Shed weight estimate. A "row" is one slice across a bay: 3 bales wide x 6 high = 18 bales
// (Shed 11: 3 x 5 = 15). Each bale is about 700 kg. Shed 2 (rejects for pickup) and the hoop
// sheds are left out of the total. Where Dean wrote a bale count, his count is used (x 700 kg);
// the row estimate only fills spots with no count. Only product lots count; rejects/fines entries are skipped.
const BALE_T = 0.7, LANES = 3;
// Pivots starting with M are 4x3x8 bales (the rest are 4x4x8). A 4x3x8 is 3/4 the size, so about
// 525 kg, and a row holds 4/3 as many (3 wide x 8 high = 24; Shed 11: 20). Tonnes per row stay the same.
const SMALL = (lot) => /^M[A-Z0-9]*-\d\d-\d/.test(lot);
const SMALL_T = 0.525;
const PER_ROW = (shed) => shed === 'Shed 11' ? 15 : 18;
const EXCLUDED = (shed) => shed === 'Shed 2' ? 'rejects waiting for pickup' : /^Hoop/i.test(shed) ? 'hoop shed' : '';
const shedMap = new Map();
const checks = [];
for (const r of finder.rows) {
  const name = r.shed.replace('Hoop shed ', 'Hoop ');
  if (!shedMap.has(name)) shedMap.set(name, {shed: name, excluded: EXCLUDED(r.shed), perRow: PER_ROW(r.shed), rows: 0, estBales: 0, counted: 0, gapBales: 0, estT: 0, countedT: 0, gapT: 0, small: 0, lots: new Set(), placements: 0, noCount: 0, other: 0});
  const s = shedMap.get(name);
  if (r.kind !== 'lot') { s.other += r.bales || 0; continue; }
  const lanes = (r.rows && r.rows.length) || 1, pos = r.pto - r.pfrom + 1;
  const small = SMALL(r.lot), bt = small ? SMALL_T : BALE_T;
  const rowsEq = pos * lanes / LANES, est = rowsEq * s.perRow * (small ? 4 / 3 : 1);
  s.rows += rowsEq; s.estBales += est; s.estT += est * bt; s.counted += r.bales || 0; s.countedT += (r.bales || 0) * bt;
  s.lots.add(r.lot); s.placements++; if (small) s.small++;
  if (!r.bales) { s.noCount++; s.gapBales += est; s.gapT += est * bt; }
  if (!s.excluded) {
    if (!r.bales) checks.push({shed: name, bay: r.bay, lot: r.lot, counted: null, est: Math.round(est)});
    else if (r.bales > est * 1.25 || r.bales < est * 0.75) checks.push({shed: name, bay: r.bay, lot: r.lot, counted: r.bales, est: Math.round(est)});
  }
}
const sheds = [...shedMap.values()].map((s) => ({shed: s.shed, excluded: s.excluded, perRow: s.perRow, rows: Math.round(s.rows * 10) / 10,
  estBales: Math.round(s.estBales), estMT: Math.round(s.estT), counted: s.counted, countedMT: Math.round(s.countedT), small: s.small,
  // Best figure: Dean's count where he wrote one, the row estimate where he didn't.
  gapMT: Math.round(s.gapT), bestMT: Math.round(s.countedT + s.gapT),
  lots: s.lots.size, placements: s.placements, noCount: s.noCount, other: s.other}));
const shedEst = {baleT: BALE_T, smallT: SMALL_T, lanes: LANES, checks: checks.sort((a, b) => Math.abs((b.counted || 0) - b.est) - Math.abs((a.counted || 0) - a.est))};

const payload = JSON.stringify({built: new Date().toISOString().slice(0, 10), through, source, map: finder.map, shifts, sheds, shedEst});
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
console.log(`${blob.v ? 'locked' : 'NO PASSWORD'}: wrote ${out}: ${rows.length} shift rows through ${through}, ${sheds.length} sheds, best ${sheds.filter((x) => !x.excluded).reduce((a, x) => a + x.bestMT, 0)} MT in sheds, ${(payload.length / 1024).toFixed(0)} KB data`);
