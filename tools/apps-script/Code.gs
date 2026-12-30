/**
 * Kainai Forage reports: receives Daily Equipment Checks and Downtime Event Reports
 * from the Operations Hub, saves each one as a row in this Google Sheet, and emails it.
 * Shift Numbers (foremen; same password, ATTENDANCE_PIN) are saved one row per lot in the "Shift Lots" tab; Claude copies them into Plant Reports after each shift.
 * Attendance Reports (supervisors only; page password checked against script property ATTENDANCE_PIN) are emailed to HR_EMAIL and not stored.
 *
 * Set up once, signed in as wildemetalworks@gmail.com:
 *   1. Make a new Google Sheet (sheets.new) and name it "Kainai Reports".
 *   2. Extensions > Apps Script. Delete what is there, paste this whole file, Save.
 *   3. Pick "setup" in the function list at the top and press Run. Allow access when asked.
 *      It makes the tabs and sends you a test email.
 *   4. Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone.
 *      Deploy, then copy the Web app URL (ends in /exec) and send it to Claude.
 *
 * PDF copies to Dropbox (each report is also saved as a PDF, attached to its email and
 * filed in Dropbox under DROPBOX_FOLDER/<Daily Checks | Downtime/Steffany | Downtime/Sea Biscuit>/<YYYY-MM>/):
 *   a. dropbox.com/developers/apps > Create app > Scoped access > Full Dropbox > name it e.g. "Kainai Reports".
 *   b. In the app's Permissions tab tick files.content.write, press Submit.
 *   c. In the Settings tab copy the App key and App secret.
 *   d. Here: Project Settings (gear) > Script properties > add DROPBOX_APP_KEY and DROPBOX_APP_SECRET.
 *   e. Run "dropboxStep1". Open the link it prints (View > Logs / Execution log), press Allow, copy the code.
 *   f. Add a script property DROPBOX_CODE with that code, then run "dropboxStep2".
 *      It saves a long-lasting key and puts a test PDF in Dropbox. Until then reports still save and email.
 */

// ---- Settings -------------------------------------------------------------
const EMAIL_TO = 'wildemetalworks@gmail.com';   // more than one: 'a@x.com,b@y.com'
const EMAIL_CHECKS = 'none';                      // 'all' = every daily check, 'fails' = only checks with a failed item, 'none'
const EMAIL_EVENTS = 'none';                      // 'all' or 'none'
const HR_EMAIL = 'hr@kainaiforage.ca';            // attendance reports go here
// The attendance page password (same one supervisors type to open the page) lives in
// Project Settings > Script properties as ATTENDANCE_PIN (never in this file).
const DROPBOX_FOLDER = '/Kainai Reports';         // where the PDFs go in Dropbox
const ATTACH_PDF = true;                          // attach the PDF to each email
// ---------------------------------------------------------------------------

const TABS = {
  checks: ['Submitted', 'Date', 'Equipment', 'Unit', 'Operator', 'Result', 'Failed items', 'Items not checked', 'Notes'],
  items: ['Submitted', 'Date', 'Unit', 'Operator', 'Item', 'Status', 'Notes'],
  // First 11 columns match the Data tabs of the KPI Dashboard workbook (Year to Repair).
  event: ['Year', 'Month', 'Day', 'Time of Down Event', 'Day/Night', 'Shift Length (Hours)', 'Minutes Down', 'Area', 'Planned/Unplanned',
          'Description of Failure', 'Repair', 'Type', 'OEM issue', 'Fixed?', 'Reported by', 'Repaired by', 'Supervisor', 'Submitted'],
  lots: ['Submitted', 'Submission ID', 'Date', 'Plant', 'Shift', 'Foreman', 'Lot', 'Ref #', 'Product ID', 'Format', 'Big Bales', 'Finished Bales',
         'Wrap Blocks', 'Lot Weight Kg', 'Avg Kg', 'MT', 'Press Cycles', 'Crew', 'Notes'],
};
const TAB_NAMES = { checks: 'Daily Checks', items: 'Check Items', new: 'Downtime - Steffany', old: 'Downtime - Sea Biscuit', lots: 'Shift Lots', log: 'Log' };

function setup() {
  tab_(TAB_NAMES.checks, TABS.checks);
  tab_(TAB_NAMES.items, TABS.items);
  tab_(TAB_NAMES.new, TABS.event);
  tab_(TAB_NAMES.old, TABS.event);
  tab_(TAB_NAMES.lots, TABS.lots);
  const first = SpreadsheetApp.getActive().getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && SpreadsheetApp.getActive().getSheets().length > 1) SpreadsheetApp.getActive().deleteSheet(first);
  MailApp.sendEmail(EMAIL_TO, 'Kainai Reports: setup done', 'This sheet is ready to receive daily checks and downtime event reports:\n' + SpreadsheetApp.getActive().getUrl());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.type === 'attendance') return json_(sendAttendance_(d));
    if (d.type === 'lots') return json_(saveLots_(d));
    if (d.type === 'event') saveEvent_(d); else saveCheck_(d);
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Attendance reports: checked against the PIN, then emailed to HR. Nothing is stored in the sheet.
function sendAttendance_(d) {
  const pin = String(props_().getProperty('ATTENDANCE_PIN') || '');
  if (!pin) return { ok: false, error: 'The attendance PIN has not been set up yet (script property ATTENDANCE_PIN).' };
  if (String(d.pin || '') !== pin) return { ok: false, error: 'PIN' };
  const r = d.report || {};
  const rows = [['Employee', r.emp], ['Date', (r.date || '') + (r.time ? ' · ' + r.time : '')], ['Plant / shift', [r.plant, r.shift].filter(String).join(' · ')],
    ['Situation', r.situation], ['Vacation dates', r.vac || '–'], ['Reason given', r.reason || '–'],
    ['Possible protected reason', r.protectedReason ? 'YES: HR to follow up with the employee' : 'No'], ['Supervisor decision', r.decision],
    ['Told the employee about points', r.points], ['Reminded of attendance process', r.reminded || '–'], ['Notes', r.notes || '–'], ['Submitted by', r.sup]];
  const html = '<p style="font-family:Arial,sans-serif;color:#17241f">Attendance report from the Kainai Operations Hub.</p>' +
    '<table style="font-family:Arial,sans-serif;font-size:14px;border-collapse:collapse">' + rows.map(function (p) {
      return '<tr><td style="padding:6px 12px 6px 0;color:#5e6b67;font-weight:bold;vertical-align:top">' + esc_(p[0]) + '</td><td style="padding:6px 0">' + esc_(p[1]) + '</td></tr>';
    }).join('') + '</table>';
  const text = rows.map(function (p) { return p[0] + ': ' + p[1]; }).join('\n');
  MailApp.sendEmail({ to: HR_EMAIL, subject: 'Attendance: ' + (r.emp || '?') + ' · ' + (r.situation || '') + ' · ' + (r.date || '') + (r.protectedReason ? ' · HR follow-up' : ''),
    body: text, htmlBody: html, name: 'Kainai Operations Hub' });
  return { ok: true };
}

// Shift Numbers from foremen: one row per lot. Sending again for the same shift adds new rows with the same
// Submission ID; the newest rows for a date + plant + shift are the ones copied into Plant Reports.
function saveLots_(d) {
  const pin = String(props_().getProperty('ATTENDANCE_PIN') || '');
  if (!pin) return { ok: false, error: 'The hub password has not been set up yet (script property ATTENDANCE_PIN).' };
  if (String(d.pin || '') !== pin) return { ok: false, error: 'PIN' };
  const s = d.shift || {}, lots = (d.lots || []).slice(0, 8);
  if (!s.date || !s.plant || !s.shift || !lots.length) return { ok: false, error: 'Missing shift details or lots.' };
  const now = new Date(), n = function (v) { return v === null || v === undefined || v === '' ? '' : Number(v); };
  const rows = lots.map(function (l, i) {
    const kg = n(l.kg), fin = n(l.finished);
    return [now, String(d.id || ''), s.date, s.plant, s.shift, s.foreman || '', i + 1, l.ref || '', l.product || '', l.format || '',
      n(l.bigBales), fin, n(l.blocks), kg, kg && fin ? Math.round(kg / fin * 10) / 10 : '', kg ? Math.round(kg) / 1000 : '', n(s.cycles), s.crew || '', s.notes || ''];
  });
  const t = tab_(TAB_NAMES.lots, TABS.lots);
  t.getRange(t.getLastRow() + 1, 1, rows.length, TABS.lots.length).setValues(rows);
  return { ok: true, rows: rows.length };
}

function doGet() { return json_({ ok: true, service: 'Kainai Reports' }); }

function saveCheck_(d) {
  const now = new Date();
  const items = d.items || [];
  const failed = items.filter(function (i) { return i.status === 'Fail'; });
  const unchecked = items.filter(function (i) { return i.status === 'Not checked'; }).length;
  const notes = items.filter(function (i) { return i.notes && i.notes !== 'No notes'; }).map(function (i) { return i.name + ': ' + i.notes; }).join(' | ');
  const result = failed.length ? 'FAIL' : 'PASS';
  tab_(TAB_NAMES.checks, TABS.checks).appendRow([now, d.date, d.equipmentType, d.equipmentId, d.operator, result,
    failed.map(function (i) { return i.name + (i.notes && i.notes !== 'No notes' ? ' (' + i.notes + ')' : ''); }).join(' | '), unchecked, notes]);
  const itemsTab = tab_(TAB_NAMES.items, TABS.items);
  if (items.length) itemsTab.getRange(itemsTab.getLastRow() + 1, 1, items.length, 7)
    .setValues(items.map(function (i) { return [now, d.date, d.equipmentId, d.operator, i.name, i.status, i.notes === 'No notes' ? '' : i.notes]; }));
  const pdf = checkPdf_(d, items, failed, result);
  file_(pdf, 'Daily Checks/' + String(d.date).slice(0, 7));
  if (EMAIL_CHECKS === 'all' || (EMAIL_CHECKS === 'fails' && failed.length)) {
    const rows = items.map(function (i) {
      const c = i.status === 'Fail' ? '#b3412f' : i.status === 'Pass' ? '#276b5f' : '#888';
      return '<tr><td style="padding:4px 8px;border-bottom:1px solid #ddd">' + esc_(i.name) + '</td><td style="padding:4px 8px;border-bottom:1px solid #ddd;color:' + c + ';font-weight:bold">' +
        esc_(i.status) + '</td><td style="padding:4px 8px;border-bottom:1px solid #ddd">' + esc_(i.notes === 'No notes' ? '' : i.notes) + '</td></tr>';
    }).join('');
    MailApp.sendEmail({
      to: EMAIL_TO,
      subject: (failed.length ? 'FAIL - ' : '') + 'Daily check ' + d.equipmentId + ' - ' + d.date + ' - ' + d.operator,
      htmlBody: '<h2 style="color:' + (failed.length ? '#b3412f' : '#276b5f') + '">Daily Equipment Check: ' + result + '</h2>' +
        '<p><b>Date:</b> ' + esc_(d.date) + '<br><b>Equipment:</b> ' + esc_(d.equipmentType) + ' ' + esc_(d.equipmentId) + '<br><b>Operator:</b> ' + esc_(d.operator) + '</p>' +
        (failed.length ? '<p style="color:#b3412f"><b>Do not operate until the failed items are fixed or signed off.</b></p>' : '') +
        '<table style="border-collapse:collapse;font-family:Arial,sans-serif;font-size:14px">' + rows + '</table>' +
        '<p style="color:#888;font-size:12px">Saved to ' + SpreadsheetApp.getActive().getUrl() + '</p>',
      attachments: ATTACH_PDF ? [pdf] : [],
    });
  }
}

function saveEvent_(d) {
  const x = d.extra || {};
  const name = d.plant === 'old' ? TAB_NAMES.old : TAB_NAMES.new;
  const row = (d.row || []).slice(0, 11);
  while (row.length < 11) row.push('');
  for (let i = 0; i < row.length; i++) if (/^\d+(\.\d+)?$/.test(String(row[i]))) row[i] = Number(row[i]);  // numbers, not text
  tab_(name, TABS.event).appendRow(row.concat([x.type || '', x.oem || '', x.fixed || '', x.reportedBy || '', x.repairedBy || '', x.sup || '', new Date()]));
  const pdf = d.report ? eventPdf_(d.report) : null;
  if (pdf) file_(pdf, 'Downtime/' + (d.plant === 'old' ? 'Sea Biscuit' : 'Steffany') + '/' + String(d.report.date).slice(0, 7));
  if (EMAIL_EVENTS === 'all') {
    MailApp.sendEmail({
      to: EMAIL_TO,
      subject: 'Downtime ' + (d.plant === 'old' ? 'Sea Biscuit' : 'Steffany') + ' - ' + (row[7] || '') + ' - ' + (row[6] || '?') + ' min - ' + row[1] + ' ' + row[2],
      body: (d.text || '') + '\n\nSaved to ' + SpreadsheetApp.getActive().getUrl(),
      attachments: ATTACH_PDF && pdf ? [pdf] : [],
    });
  }
}

// ---- PDFs --------------------------------------------------------------------
const PDF_CSS = 'body{font-family:Arial,sans-serif;font-size:11pt;color:#17241f}h1{font-size:18pt;margin:0}' +
  '.bar{background:#276b5f;color:#fff;padding:12px 16px;border-bottom:5px solid #85c883}.bar div{font-size:10pt}' +
  'h2{font-size:12pt;color:#276b5f;border-bottom:2px solid #276b5f;margin:16px 0 6px;padding-bottom:2px}' +
  'table{border-collapse:collapse;width:100%}td,th{border:1px solid #cfd8d4;padding:5px 7px;text-align:left;vertical-align:top}' +
  'th{background:#eef3f1;width:30%}.fail{color:#b3412f;font-weight:bold}.pass{color:#276b5f;font-weight:bold}' +
  '.warn{background:#f9e3df;color:#b3412f;font-weight:bold;padding:8px 12px;margin-top:10px}.foot{color:#777;font-size:8pt;margin-top:18px}';

function pdfFrom_(title, inner, filename) {
  const html = '<html><head><meta charset="utf-8"><style>' + PDF_CSS + '</style></head><body>' +
    '<div class="bar"><h1>' + esc_(title) + '</h1><div>Kainai Forage</div></div>' + inner +
    '<div class="foot">Submitted ' + esc_(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')) + ' from the Kainai Operations Hub</div></body></html>';
  return Utilities.newBlob(html, MimeType.HTML, 'report.html').getAs(MimeType.PDF).setName(filename);
}
function rows_(pairs) { return '<table>' + pairs.map(function (p) { return '<tr><th>' + esc_(p[0]) + '</th><td>' + p[1] + '</td></tr>'; }).join('') + '</table>'; }
function safe_(s) { return String(s || '').replace(/[\\/:*?"<>|]/g, '-').replace(/\s+/g, ' ').trim(); }

function checkPdf_(d, items, failed, result) {
  const list = '<table><tr><th style="width:55%">Item</th><th style="width:12%">Result</th><th>Notes</th></tr>' + items.map(function (i) {
    return '<tr><td>' + esc_(i.name) + '</td><td class="' + (i.status === 'Fail' ? 'fail' : i.status === 'Pass' ? 'pass' : '') + '">' + esc_(i.status) +
      '</td><td>' + esc_(i.notes === 'No notes' ? '' : i.notes) + '</td></tr>';
  }).join('') + '</table>';
  const inner = rows_([['Date', esc_(d.date)], ['Equipment', esc_(d.equipmentType)], ['Unit', esc_(d.equipmentId)], ['Operator', esc_(d.operator)],
    ['Result', '<span class="' + (failed.length ? 'fail' : 'pass') + '">' + result + '</span>']]) +
    (failed.length ? '<div class="warn">Do not operate until the failed items are fixed or signed off.</div>' : '') + '<h2>Checklist</h2>' + list;
  return pdfFrom_('Daily Equipment Check', inner, safe_(d.date + ' ' + d.equipmentId + ' ' + d.operator + ' ' + result) + '.pdf');
}

function eventPdf_(r) {
  const list = function (a) { return a && a.length ? esc_(a.join(', ')) : '–'; };
  const h = Math.floor((r.mins || 0) / 60), m = (r.mins || 0) % 60;
  const inner = '<h2>When</h2>' + rows_([['Date', esc_(r.date)], ['Shift', esc_((r.shift || '–') + ' (' + (r.len || '?') + ')')], ['Downtime started', esc_(r.start)],
      ['Total downtime', esc_(h + ' h ' + m + ' min (' + (r.mins == null ? '?' : r.mins) + ' min)')]]) +
    '<h2>Area causing the downtime</h2>' + rows_([['Area', esc_(r.area) + (r.strapper ? ' · strapper #' + esc_(r.strapper) : '')]]) +
    '<h2>What happened</h2>' + rows_([['What happened', list(r.happened)], ['Type', esc_(r.type || '–')], [r.oemLabel || 'OEM issue?', esc_(r.oem || '–')], ['Details', esc_(r.details || '–')]]) +
    '<h2>Repair performed</h2>' + rows_([['Repair', list(r.repairs)], ['Fixed?', esc_(r.fixed || '–')]]) +
    '<h2>Sign-off</h2>' + rows_([['Reported by', esc_(r.reportedBy || '')], ['Repaired by', esc_(r.repairedBy || '')], ['Supervisor initials', esc_(r.sup || '')]]);
  const name = safe_(r.date + ' ' + String(r.start || '').replace(':', '.') + ' ' + (r.plantName || '').split(' (')[0] + ' ' + r.area + ' ' + r.mins + 'min') + '.pdf';
  return pdfFrom_('Downtime Event Report – ' + (r.plantName || ''), inner, name);
}

// ---- Dropbox ------------------------------------------------------------------
function props_() { return PropertiesService.getScriptProperties(); }

function file_(blob, sub) {
  if (!blob || !props_().getProperty('DROPBOX_REFRESH_TOKEN')) return;
  try { dropboxUpload_(blob, DROPBOX_FOLDER + '/' + sub + '/' + blob.getName()); }
  catch (err) { log_('Dropbox upload failed for ' + blob.getName() + ': ' + err); }
}

function dropboxToken_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('dbx');
  if (hit) return hit;
  const p = props_();
  const res = UrlFetchApp.fetch('https://api.dropboxapi.com/oauth2/token', { method: 'post', muteHttpExceptions: true,
    payload: { grant_type: 'refresh_token', refresh_token: p.getProperty('DROPBOX_REFRESH_TOKEN'), client_id: p.getProperty('DROPBOX_APP_KEY'), client_secret: p.getProperty('DROPBOX_APP_SECRET') } });
  const j = JSON.parse(res.getContentText());
  if (!j.access_token) throw new Error('Dropbox token: ' + res.getContentText());
  cache.put('dbx', j.access_token, Math.min(3 * 3600, (j.expires_in || 3600) - 300));
  return j.access_token;
}

function dropboxUpload_(blob, path) {
  // Dropbox-API-Arg must be ASCII: escape anything else.
  const arg = JSON.stringify({ path: path, mode: 'add', autorename: true, mute: true }).replace(/[^\x20-\x7e]/g, function (c) { return '\\u' + ('000' + c.charCodeAt(0).toString(16)).slice(-4); });
  const res = UrlFetchApp.fetch('https://content.dropboxapi.com/2/files/upload', { method: 'post', contentType: 'application/octet-stream', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + dropboxToken_(), 'Dropbox-API-Arg': arg }, payload: blob.getBytes() });
  if (res.getResponseCode() !== 200) throw new Error(res.getResponseCode() + ' ' + res.getContentText());
}

function dropboxStep1() {
  const key = props_().getProperty('DROPBOX_APP_KEY');
  if (!key) throw new Error('Add the script property DROPBOX_APP_KEY first (Project Settings > Script properties).');
  console.log('Open this link, press Allow, then copy the code into a script property called DROPBOX_CODE and run dropboxStep2:\n' +
    'https://www.dropbox.com/oauth2/authorize?client_id=' + encodeURIComponent(key) + '&response_type=code&token_access_type=offline');
}

function dropboxStep2() {
  const p = props_();
  const res = UrlFetchApp.fetch('https://api.dropboxapi.com/oauth2/token', { method: 'post', muteHttpExceptions: true,
    payload: { code: String(p.getProperty('DROPBOX_CODE') || '').trim(), grant_type: 'authorization_code', client_id: p.getProperty('DROPBOX_APP_KEY'), client_secret: p.getProperty('DROPBOX_APP_SECRET') } });
  const j = JSON.parse(res.getContentText());
  if (!j.refresh_token) throw new Error('Dropbox did not give a key. Run dropboxStep1 again for a fresh code (codes expire after a few minutes). ' + res.getContentText());
  p.setProperty('DROPBOX_REFRESH_TOKEN', j.refresh_token);
  p.deleteProperty('DROPBOX_CODE');
  CacheService.getScriptCache().remove('dbx');
  const test = pdfFrom_('Test', '<p>Dropbox is connected. Reports will be filed here.</p>', 'Kainai Reports connected.pdf');
  dropboxUpload_(test, DROPBOX_FOLDER + '/Kainai Reports connected.pdf');
  console.log('Connected. Test PDF saved to ' + DROPBOX_FOLDER + ' in Dropbox.');
}

function log_(msg) { console.error(msg); tab_(TAB_NAMES.log, ['When', 'Message']).appendRow([new Date(), msg]); }

function tab_(name, header) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#276b5f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
