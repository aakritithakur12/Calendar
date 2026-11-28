// Advance Notice Bureau: the filing cabinet.
// Paste this into Extensions > Apps Script of your Google Sheet, run "setup" once,
// then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).

const STATUS_COL = 13; // column M

function setup() {
  const ss = SpreadsheetApp.getActive();
  let req = ss.getSheetByName('Requests') || ss.insertSheet('Requests');
  req.getRange(1, 1, 1, 15).setValues([[
    'Submitted', 'ID', 'Name', 'Plan', 'Day', 'Time', 'Days notice', 'Notice level',
    'Sweeteners', 'Rush excuse', 'Message', 'Same-day attempts so far', 'Status', 'Emailed him', 'Counter-offer (your suggestion)'
  ]]).setFontWeight('bold');
  req.setFrozenRows(1);
  req.hideColumns(2);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Pending', 'Approved', 'Declined', 'Counter-offer'], true).build();
  req.getRange(2, STATUS_COL, 999, 1).setDataValidation(rule);

  let set = ss.getSheetByName('Settings') || ss.insertSheet('Settings');
  set.getRange('A1:A4').setValues([['Hall pass for today (tick to excuse him)'], ['Hall pass date (filled in for you)'], ['Same-day attempts blocked'], ['His email (for approve/decline emails)']]);
  set.getRange('B1').insertCheckboxes();
  if (today_() === '2026-11-28') { set.getRange('B1').setValue(true); set.getRange('B2').setValue(today_()); } // excused on launch day
  if (set.getRange('B3').getValue() === '') set.getRange('B3').setValue(0);
  set.getRange('B2').setNumberFormat('@');
  set.autoResizeColumn(1);
  // Emails him when you change a Status. Needs an installable trigger (simple ones can't send mail).
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'onStatusEdit')) {
    ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  }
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
  return n > 0 ? sh.getRange(2, 1, n, 15).getDisplayValues() : [];
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const set = SpreadsheetApp.getActive().getSheetByName('Settings');
  const passOn = set.getRange('B1').getValue() === true;
  const passDate = String(set.getRange('B2').getDisplayValue());
  const want = new Set(String(p.ids || '').split(',').filter(String));
  const taken = [], statuses = {}, counters = {};
  rows_().forEach(r => {
    const status = (r[12] || 'Pending').toLowerCase();
    if (status !== 'declined' && status !== 'counter-offer') taken.push(r[4] + '|' + r[5]);
    if (want.has(r[1])) {
      statuses[r[1]] = status;
      if (status === 'counter-offer' && r[14]) counters[r[1]] = r[14];
    }
  });
  return json_({ taken, statuses, counters, hallPass: passOn && passDate === (p.today || today_()) });
}

const SITE = 'https://aakritithakur12.github.io/Calendar/';

function onStatusEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== 'Requests') return;
  const first = Math.max(e.range.getRow(), 2), last = e.range.getLastRow();
  if (e.range.getColumn() > STATUS_COL + 2 || e.range.getLastColumn() < STATUS_COL || last < first) return;
  const to = String(SpreadsheetApp.getActive().getSheetByName('Settings').getRange('B4').getValue()).trim();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(to)) return;
  for (let row = first; row <= last; row++) {
    const r = sh.getRange(row, 1, 1, 15).getDisplayValues()[0];
    const status = r[12].toLowerCase(), counter = r[14].trim();
    if (!['approved', 'declined', 'counter-offer'].includes(status)) continue;
    if (status === 'counter-offer' && !counter) continue; // wait until you've typed the suggestion
    const marker = status === 'counter-offer' ? 'Counter-offer: ' + counter : r[12];
    if (r[13] === marker) continue;
    const [y, m, d] = r[4].split('-').map(Number), [hh, mm] = r[5].split(':').map(Number);
    const when = Utilities.formatDate(new Date(y, m - 1, d, hh, mm), Session.getScriptTimeZone(), "EEE, MMM d 'at' h:mm a");
    const subject = status === 'approved' ? 'APPROVED: ' + r[3] + ' on ' + when
      : status === 'declined' ? 'DECLINED: ' + r[3] + ' on ' + when
      : 'COUNTER-OFFER: ' + r[3] + ' on ' + when;
    const body = status === 'counter-offer'
      ? 'The Advance Notice Bureau has reviewed your request for ' + r[3] + ' on ' + when + ' and issued a COUNTER-OFFER:\n\n    "' + counter + '"\n\nIf that works, book it through the proper channels (yes, really): ' + SITE
      : status === 'approved'
      ? 'Good news from the Advance Notice Bureau.\n\nYour request for ' + r[3] + ' on ' + when + ' has been officially stamped APPROVED.\n\nPlease arrive on time. The Bureau is watching.\n\nNeed something else? Book it properly: ' + SITE
      : 'The Advance Notice Bureau regrets to inform you that your request for ' + r[3] + ' on ' + when + ' has been DECLINED.\n\nThis is not personal. (It might be a little personal.) Please pick another slot: ' + SITE;
    try {
      MailApp.sendEmail({ to: to, subject: subject, body: body, name: 'Advance Notice Bureau' });
      sh.getRange(row, 14).setValue(marker);
    } catch (err) { console.log('Email to him failed: ' + err); }
  }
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
      const clash = rows_().some(r => r[4] === b.day && r[5] === b.slot && !['declined', 'counter-offer'].includes((r[12] || '').toLowerCase()));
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
