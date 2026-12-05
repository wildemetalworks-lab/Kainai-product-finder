// Loader bodies, tested in node, then pasted into the dashboard page.
const loadShifts = ({answer}) => {
  if (answer && answer.error) throw new Error(answer.error.message || String(answer.error));
  const text = typeof answer === 'string' ? answer : (answer && answer.text) || '';
  if (!text) throw new Error('Dropbox returned no text for 2026 Plant Reports.xlsm');
  const MON = {Jan:1,Feb:2,Mar:3,Apr:4,May:5,Jun:6,Jul:7,Aug:8,Sep:9,Oct:10,Nov:11,Dec:12};
  const FORMATS = {'H/Cut (strap & wrap)':'hcut','F/Cut (strap & wrap)':'fcut_sw','F/Cut (Bulk)':'fcut_bulk','Big Bale Mag':'bbmag','Big Bale raw':'bbraw'};
  const CUST = ['ARATA','CTC GREEN','FUJII','GIH','HEALEY HAY','J-AGRI','KAISE','KOREA SILO','MIDDLE EAST AG','NFI TRADE','NOGAMI','NUTRITIONAL','SEOWON','SHARJAH','UK RANSLEY','WOOILL'];
  const SKU = /^[A-Z]{1,2}\d{0,2}[A-Z]?-2\d-\d/;
  const num = (s) => /^-?\d+(\.\d+)?$/.test(s) ? Number(s) : null;
  const rows = [];
  let date = null, cur = null;
  const flush = () => { if (cur) rows.push(cur); cur = null; };
  for (const line of text.split('\n')) {
    const d = /^([A-Z][a-z]{2}) (\d\d),(\d{4})\s*$/.exec(line);
    if (d && MON[d[1]]) { flush(); date = `${d[3]}-${String(MON[d[1]]).padStart(2,'0')}-${d[2]}`; continue; }
    if (!date) continue;
    const p = line.split('\t').map((s) => s.trim());
    const sh = /^Plant (\d) (Day|Night) Shift/.exec(p[1] || '');
    if (sh) {
      flush();
      cur = {date, month: date.slice(0,7), plant: 'Plant ' + sh[1], shift: sh[2], mt: 0, crew: 0,
             hcut: 0, fcut: 0, bbmag: 0, bbraw: 0, products: [], customers: [], note: ''};
      continue;
    }
    if (!cur) continue;
    if (/^(Crew|Trainee)/.test(p[1] || '')) {
      const name = p[2] || '';
      if (name && num(name) === null && !SKU.test(name) && !FORMATS[name]) cur.crew++;
      const fmt = p.find((x) => FORMATS[x]);
      const mt = num(p[p.length - 1]);
      if (fmt && mt) {
        const k = FORMATS[fmt];
        if (k === 'hcut') cur.hcut += mt; else if (k === 'bbmag') cur.bbmag += mt; else if (k === 'bbraw') cur.bbraw += mt; else cur.fcut += mt;
        const sku = p.find((x) => SKU.test(x));
        if (sku && !cur.products.includes(sku)) cur.products.push(sku);
        const c = p.find((x) => CUST.includes(x.toUpperCase()));
        if (c && !cur.customers.includes(c.toUpperCase())) cur.customers.push(c.toUpperCase());
      }
      continue;
    }
    if (/^Total Metric Tons/.test(p[1] || '') && p.length > 3) { cur.note = p.slice(3).filter(Boolean).join(' | '); continue; }
    if (p[1] === '# of times' && p[2] === 'Kg') { const v = num(p[3]); if (v !== null) cur.mt = v; continue; }
  }
  flush();
  // Keep days up to the last one that has any tonnage or note; later sheets are blank templates.
  let last = '';
  for (const r of rows) if (r.mt > 0 || r.note) last = r.date > last ? r.date : last;
  const out = rows.filter((r) => r.date <= last).map((r) => ({
    date: r.date, month: r.month, plant: r.plant, shift: r.shift,
    mt: Math.round(r.mt * 100) / 100, crew: r.crew,
    hcut_mt: Math.round(r.hcut * 10) / 10, fcut_mt: Math.round(r.fcut * 10) / 10,
    bbmag_mt: Math.round(r.bbmag * 10) / 10, bbraw_mt: Math.round(r.bbraw * 10) / 10,
    products: r.products.join(', '), customers: r.customers.join(', '), note: r.note,
    key: r.date + ' ' + r.plant + ' ' + r.shift,
  }));
  return {columns: ['key','date','month','plant','shift','mt','crew','hcut_mt','fcut_mt','bbmag_mt','bbraw_mt','products','customers','note'], rows: out};
};

const loadSheds = ({answer}) => {
  if (answer && answer.error) throw new Error(answer.error.message || String(answer.error));
  const text = typeof answer === 'string' ? answer : (answer && answer.text) || '';
  if (!text) throw new Error('Dropbox returned no text for the shed map workbook');
  const MON = {JANUARY:1,FEBRUARY:2,MARCH:3,APRIL:4,MAY:5,JUNE:6,JULY:7,AUGUST:8,SEPTEMBER:9,OCTOBER:10,NOVEMBER:11,DECEMBER:12};
  const rows = [];
  let shed = null, counted = '';
  const seen = new Map();
  for (const line of text.split('\n')) {
    if (line && !line.startsWith('\t')) {
      const h = line.trim();
      shed = /^Shed #\d+/i.test(h) ? h.replace(/^Shed #/i, 'Shed ') : /^Hoop/i.test(h) ? h.replace(/\)$/, '').replace('Hoop Shed', 'Hoop') : null;
      counted = '';
      continue;
    }
    if (!shed) continue;
    const dm = /([A-Z]+)-(\d{1,2})-(\d{4})/.exec(line);
    if (dm && MON[dm[1]] && !counted) counted = `${dm[3]}-${String(MON[dm[1]]).padStart(2,'0')}-${dm[2].padStart(2,'0')}`;
    for (const cell of line.split('\t')) {
      const m = /^\s*([A-Z]{1,2}\d{0,2}[A-Z]?-2\d-\d)\s*(?:\(\s*(\d+)\s*\)+)?/.exec(cell);
      if (!m) continue;
      const lot = m[1];
      const crop = '20' + lot.split('-')[1];
      const cut = lot.split('-')[2] === '1' ? '1st cut' : '2nd cut';
      const flag = /\?|WRONG BAY|CHECK/i.test(cell) || /CHECK BAY|NEED TO CORRECT/i.test(line) ? cell.replace(/\s+/g, ' ').trim() : '';
      rows.push({shed, lot, crop, cut, bales: m[2] ? Number(m[2]) : null, counted, flag});
    }
  }
  // number each placement so every row has a unique key
  return {columns: ['id','shed','lot','crop','cut','bales','counted','flag'],
          rows: rows.map((r) => { const k = r.shed + '|' + r.lot; const n = (seen.get(k) || 0) + 1; seen.set(k, n); return {id: k + '|' + n, ...r}; })};
};

const loadFinished = ({answer}) => {
  if (answer && answer.error) throw new Error(answer.error.message || String(answer.error));
  const text = typeof answer === 'string' ? answer : (answer && answer.text) || '';
  if (!text) throw new Error('Dropbox returned no text for PLANT_INVENTORY.xlsx');
  const LOT = /^([A-Z]{1,2}\d{0,2}[A-Z]?-2\d-\d(?:\/[A-Z]{1,2}\d{0,2}[A-Z]?-2\d-\d)?|MIX)(\s+(?:BB|H\/C))?$/;
  const rows = [];
  let area = null, updated = '';
  const lines = text.split('\n');
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (line && !line.startsWith('\t')) {
      const h = line.trim();
      area = /^New Plant/i.test(h) ? ['New Plant', 'Pressed'] : /^Old Plant/i.test(h) ? ['Old Plant', 'Pressed'] : /^Over press/i.test(h) ? ['New Plant', 'Over-pressed'] : null;
      continue;
    }
    if (!area) continue;
    const p = line.split('\t').map((s) => s.trim()).filter(Boolean);
    const u = /Date:\s*(.+)$/.exec(line); if (u) { updated = u[1].trim(); continue; }
    // A row of numbers followed by a row of lots (same count) pairs by position.
    const nums = [];
    for (const x of p) { if (/^\d+$/.test(x)) nums.push(Number(x)); else break; }
    if (nums.length > 1) {
      const next = (lines[i + 1] || '').split('\t').map((s) => s.trim()).filter(Boolean);
      if (next.length === nums.length && next.every((x) => LOT.test(x))) {
        nums.forEach((n, k) => rows.push({plant: area[0], kind: area[1], lot: next[k], qty: n}));
        lines[i + 1] = '';
      }
    }
    for (let k = 0; k < p.length; k++) {
      const m = LOT.exec(p[k]);
      if (!m) continue;
      let q = p[k + 1];
      if (area[1] === 'Over-pressed' && /^[BT]$/.test(q || '')) q = p[k + 2];
      if (/^\d+$/.test(q || '')) rows.push({plant: area[0], kind: area[1], lot: p[k], qty: Number(q)});
      else if (/PRESSING/i.test(q || '')) rows.push({plant: area[0], kind: 'Pressing now', lot: p[k], qty: null});
    }
  }
  return {columns: ['id','plant','kind','lot','qty','updated'], rows: rows.map((r, i) => ({id: String(i + 1), ...r, updated}))};
};

if (typeof module !== 'undefined') module.exports = {loadShifts, loadSheds, loadFinished};
