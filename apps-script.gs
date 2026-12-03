/**
 * Clinician Bridges calendar — live responses backend.
 * Standalone Apps Script project, bound by ID to the Google Sheet
 * "Clinician Bridges — Calendar Responses (live)".
 * Deploy → Manage deployments → Edit → New version (keeps the same /exec URL).
 *
 * Tabs it keeps:
 *   Responses   – the latest answer for each item (what the review page shows)
 *   History     – every single change, append-only, never overwritten
 *   Submissions – one row per "I'm done" press, with a link to its Excel snapshot
 * Each "I'm done" press also saves an .xlsx snapshot in the Drive folder
 * "Clinician Bridges — Calendar Submissions".
 */
const SPREADSHEET_ID = '1YtED7Es0g37ur9ErNDzwpNcc7xSBHWoOpa5RWBlXEm8';
const NOTIFY_EMAIL = 'dennis@miravo.uk';
const FOLDER_NAME = 'Clinician Bridges — Calendar Submissions';
const TZ = 'Asia/Kolkata';

const TABS = {
  Responses: ['Item ID', 'Type', 'Date', 'Title', 'Status', 'Note / answer', 'Reviewer', 'Updated (IST)'],
  History: ['Logged (IST)', 'Logged (UTC)', 'Item ID', 'Type', 'Date', 'Title', 'Status', 'Note / answer', 'Reviewer'],
  Submissions: ['Submitted (IST)', 'Submitted (UTC)', 'Reviewer', 'Reviewer email', 'Approved', 'Needs changes', 'Rejected', 'Not reviewed', 'Excel snapshot']
};

function ss_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function tab_(name) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(TABS[name]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, TABS[name].length).setFontWeight('bold').setBackground('#f3f3f3');
  }
  return sh;
}

function clean_(v) {
  let s = String(v == null ? '' : v).slice(0, 4000);
  if (/^[=+\-@']/.test(s)) s = "'" + s; // keep text as text, never a formula
  return s;
}

function txt_(v) { return "'" + v; } // store dates/times as plain text

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const values = tab_('Responses').getDataRange().getValues();
  const items = {};
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (!row[0]) continue;
    items[row[0]] = { status: row[4], note: row[5], by: row[6], at: String(row[7]) };
  }
  return json_({ ok: true, items: items });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const responses = tab_('Responses');
    const history = tab_('History');
    const values = responses.getDataRange().getValues();
    const ids = values.map(function (r) { return String(r[0]); });
    const now = new Date();
    const ist = Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm:ss');
    const utc = Utilities.formatDate(now, 'UTC', 'yyyy-MM-dd HH:mm:ss');
    const reviewer = clean_(data.reviewer || '(no name)');

    (data.items || []).slice(0, 100).forEach(function (it) {
      const id = String(it.id || '').slice(0, 20);
      if (!/^[a-z0-9]+$/i.test(id)) return;
      const row = [id, clean_(it.type), txt_(clean_(it.date)), clean_(it.title), clean_(it.status), clean_(it.note), reviewer, txt_(ist.slice(0, 16))];
      const i = ids.indexOf(id);
      if (i > 0) responses.getRange(i + 1, 1, 1, row.length).setValues([row]);
      else { responses.appendRow(row); ids.push(id); }
      history.appendRow([txt_(ist), txt_(utc), id, clean_(it.type), txt_(clean_(it.date)), clean_(it.title), clean_(it.status), clean_(it.note), reviewer]);
    });

    if (data.notify) submit_(reviewer, clean_(data.email || ''), data.counts || {}, now);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function submit_(reviewer, email, counts, now) {
  SpreadsheetApp.flush();
  const ist = Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm:ss');
  const utc = Utilities.formatDate(now, 'UTC', 'yyyy-MM-dd HH:mm:ss');
  const stamp = Utilities.formatDate(now, TZ, 'yyyy-MM-dd HHmm');
  const name = 'Clinician Bridges calendar — ' + String(reviewer).replace(/^'/, '') + ' — submitted ' + stamp + ' IST';

  // 1. Build a temporary Google Sheet holding exactly what was submitted.
  const tmp = SpreadsheetApp.create(name);
  const sh = tmp.getSheets()[0];
  sh.setName('Submission');
  const head = [
    ['Clinician Bridges — launch content calendar: client submission', ''],
    ['Submitted by', reviewer],
    ['Reviewer email', email || '—'],
    ['Submitted at (IST)', txt_(ist)],
    ['Submitted at (UTC)', txt_(utc)],
    ['Feed posts', (counts.approved || 0) + ' approved · ' + (counts.changes || 0) + ' need changes · ' + (counts.rejected || 0) + ' rejected · ' + (counts.none || 0) + ' not reviewed'],
    ['Note', 'Snapshot taken automatically the moment "I\'m done" was pressed. It is not changed afterwards.'],
    ['', '']
  ];
  sh.getRange(1, 1, head.length, 2).setValues(head);
  sh.getRange(1, 1).setFontWeight('bold').setFontSize(13);
  sh.getRange(2, 1, head.length - 2, 1).setFontWeight('bold');

  const live = tab_('Responses').getDataRange().getValues()
    .filter(function (r, i) { return i === 0 || r[0]; })
    .map(function (r) { return r.map(function (c) { return typeof c === 'string' ? clean_(c) : c; }); });
  const top = head.length + 1;
  sh.getRange(top, 1, live.length, live[0].length).setValues(live);
  sh.getRange(top, 1, 1, live[0].length).setFontWeight('bold').setBackground('#f3f3f3');
  sh.setColumnWidth(1, 160); sh.setColumnWidth(4, 380); sh.setColumnWidth(6, 380);
  SpreadsheetApp.flush();

  // 2. Export it as .xlsx into the submissions folder, then remove the temporary sheet.
  const url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx';
  const blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName(name + '.xlsx');
  const file = folder_().createFile(blob);
  DriveApp.getFileById(tmp.getId()).setTrashed(true);

  // 3. Log it and tell Dennis.
  tab_('Submissions').appendRow([txt_(ist), txt_(utc), reviewer, email || '', counts.approved || 0, counts.changes || 0, counts.rejected || 0, counts.none || 0, file.getUrl()]);
  MailApp.sendEmail({
    to: NOTIFY_EMAIL,
    subject: 'Clinician Bridges calendar — ' + String(reviewer).replace(/^'/, '') + ' submitted (' + ist + ' IST)',
    body: String(reviewer).replace(/^'/, '') + ' pressed "I\'m done" at ' + ist + ' IST (' + utc + ' UTC).\n\n' +
      'Feed posts: ' + (counts.approved || 0) + ' approved, ' + (counts.changes || 0) + ' need changes, ' +
      (counts.rejected || 0) + ' rejected, ' + (counts.none || 0) + ' not reviewed.\n\n' +
      'Excel snapshot of everything they submitted: ' + file.getUrl() + '\n' +
      'Live responses, full change history and all submissions: ' + ss_().getUrl()
  });
}

/** Run once from the editor to approve the Drive and export permissions. Creates the submissions folder if it is missing. */
function authorize() {
  folder_();
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  return 'ok';
}
