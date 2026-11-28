// Advance Notice Bureau: the filing cabinet.
// Paste this into Extensions > Apps Script of your Google Sheet, run "setup" once,
// then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).

const STATUS_COL = 13; // column M

function setup() {
  const ss = SpreadsheetApp.getActive();
  let req = ss.getSheetByName('Requests') || ss.insertSheet('Requests');
  req.getRange(1, 1, 1, 13).setValues([[
    'Submitted', 'ID', 'Name', 'Plan', 'Day', 'Time', 'Days notice', 'Notice level',
    'Sweeteners', 'Rush excuse', 'Message', 'Same-day attempts so far', 'Status'
  ]]).setFontWeight('bold');
  req.setFrozenRows(1);
  req.hideColumns(2);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Pending', 'Approved', 'Declined'], true).build();
  req.getRange(2, STATUS_COL, 999, 1).setDataValidation(rule);

  let set = ss.getSheetByName('Settings') || ss.insertSheet('Settings');
  set.getRange('A1:A3').setValues([['Hall pass for today (tick to excuse him)'], ['Hall pass date (filled in for you)'], ['Same-day attempts blocked']]);
  set.getRange('B1').insertCheckboxes();
  if (today_() === '2026-11-28') { set.getRange('B1').setValue(true); set.getRange('B2').setValue(today_()); } // excused on launch day
  if (set.getRange('B3').getValue() === '') set.getRange('B3').setValue(0);
  set.getRange('B2').setNumberFormat('@');
  set.autoResizeColumn(1);
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(s1);
}

// Ticking the hall pass box stamps today's date, so the pass expires on its own tomorrow.
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() === 'Settings' && e.range.getA1Notation() === 'B1') {
    sh.getRange('B2').setValue(e.value === 'TRUE' ? today_() : '');
  }
}

function today_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function rows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Requests');
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, 13).getDisplayValues() : [];
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const set = SpreadsheetApp.getActive().getSheetByName('Settings');
  const passOn = set.getRange('B1').getValue() === true;
  const passDate = String(set.getRange('B2').getDisplayValue());
  const want = new Set(String(p.ids || '').split(',').filter(String));
  const taken = [], statuses = {};
  rows_().forEach(r => {
    const status = (r[12] || 'Pending').toLowerCase();
    if (status !== 'declined') taken.push(r[4] + '|' + r[5]);
    if (want.has(r[1])) statuses[r[1]] = status;
  });
  return json_({ taken, statuses, hallPass: passOn && passDate === (p.today || today_()) });
}

// Emails you (the sheet's owner) about each new request.
function notify_(b) {
  try {
    const when = Utilities.formatDate(new Date(b.day + 'T' + b.slot + ':00'), Session.getScriptTimeZone(), 'EEE, MMM d \'at\' h:mm a');
    const lines = [
      String(b.who) + ' wants: ' + String(b.plan),
      'When: ' + when + ' (' + Number(b.notice) + ' days notice, ' + String(b.level) + ')',
      b.sweet ? 'Sweeteners: ' + String(b.sweet) : '',
      b.rush ? 'Rush excuse: ' + String(b.rush) : '',
      b.msg ? 'Message: ' + String(b.msg) : ''
    ].filter(Boolean);
    lines.push('', 'Approve or decline it here: ' + SpreadsheetApp.getActive().getUrl());
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      'New booking request: ' + String(b.plan).slice(0, 40) + ' on ' + when, lines.join('\n'));
  } catch (err) { console.log('Email failed: ' + err); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const b = JSON.parse(e.postData.contents);
    const set = SpreadsheetApp.getActive().getSheetByName('Settings');
    const clip = (v, n) => String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, n);
    if (b.type === 'attempt') {
      set.getRange('B3').setValue(Number(set.getRange('B3').getValue() || 0) + 1);
      return json_({ ok: true });
    }
    if (b.type === 'request') {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(b.day) || !/^\d{2}:\d{2}$/.test(b.slot)) return json_({ ok: false, error: 'bad' });
      const clash = rows_().some(r => r[4] === b.day && r[5] === b.slot && (r[12] || '').toLowerCase() !== 'declined');
      if (clash) return json_({ ok: false, error: 'taken' });
      const sh = SpreadsheetApp.getActive().getSheetByName('Requests');
      sh.appendRow([new Date(), clip(b.id, 20), clip(b.who, 40), clip(b.plan, 60), "'" + b.day, "'" + b.slot,
        Number(b.notice) || 0, clip(b.level, 40), clip(b.sweet, 200), clip(b.rush, 120), clip(b.msg, 300),
        set.getRange('B3').getValue(), 'Pending']);
      notify_(b);
      return json_({ ok: true });
    }
    return json_({ ok: false, error: 'unknown' });
  } finally {
    lock.releaseLock();
  }
}
