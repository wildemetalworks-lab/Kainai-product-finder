/**
 * Kainai Forage reports: receives Daily Equipment Checks and Downtime Event Reports
 * from the Operations Hub, saves each one as a row in this Google Sheet, and emails it.
 *
 * Set up once, signed in as wildemetalworks@gmail.com:
 *   1. Make a new Google Sheet (sheets.new) and name it "Kainai Reports".
 *   2. Extensions > Apps Script. Delete what is there, paste this whole file, Save.
 *   3. Pick "setup" in the function list at the top and press Run. Allow access when asked.
 *      It makes the tabs and sends you a test email.
 *   4. Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone.
 *      Deploy, then copy the Web app URL (ends in /exec) and send it to Claude.
 */

// ---- Settings -------------------------------------------------------------
const EMAIL_TO = 'wildemetalworks@gmail.com';   // more than one: 'a@x.com,b@y.com'
const EMAIL_CHECKS = 'all';                      // 'all' = every daily check, 'fails' = only checks with a failed item, 'none'
const EMAIL_EVENTS = 'all';                      // 'all' or 'none'
// ---------------------------------------------------------------------------

const TABS = {
  checks: ['Submitted', 'Date', 'Equipment', 'Unit', 'Operator', 'Result', 'Failed items', 'Items not checked', 'Notes'],
  items: ['Submitted', 'Date', 'Unit', 'Operator', 'Item', 'Status', 'Notes'],
  // First 11 columns match the Data tabs of the KPI Dashboard workbook (Year to Repair).
  event: ['Year', 'Month', 'Day', 'Time of Down Event', 'Day/Night', 'Shift Length (Hours)', 'Minutes Down', 'Area', 'Planned/Unplanned',
          'Description of Failure', 'Repair', 'Type', 'OEM issue', 'Fixed?', 'Reported by', 'Repaired by', 'Supervisor', 'Submitted'],
};
const TAB_NAMES = { checks: 'Daily Checks', items: 'Check Items', new: 'Downtime - Steffany', old: 'Downtime - Sea Biscuit' };

function setup() {
  tab_(TAB_NAMES.checks, TABS.checks);
  tab_(TAB_NAMES.items, TABS.items);
  tab_(TAB_NAMES.new, TABS.event);
  tab_(TAB_NAMES.old, TABS.event);
  const first = SpreadsheetApp.getActive().getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && SpreadsheetApp.getActive().getSheets().length > 1) SpreadsheetApp.getActive().deleteSheet(first);
  MailApp.sendEmail(EMAIL_TO, 'Kainai Reports: setup done', 'This sheet is ready to receive daily checks and downtime event reports:\n' + SpreadsheetApp.getActive().getUrl());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.type === 'event') saveEvent_(d); else saveCheck_(d);
    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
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
  if (EMAIL_EVENTS === 'all') {
    MailApp.sendEmail({
      to: EMAIL_TO,
      subject: 'Downtime ' + (d.plant === 'old' ? 'Sea Biscuit' : 'Steffany') + ' - ' + (row[7] || '') + ' - ' + (row[6] || '?') + ' min - ' + row[1] + ' ' + row[2],
      body: (d.text || '') + '\n\nSaved to ' + SpreadsheetApp.getActive().getUrl(),
    });
  }
}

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
