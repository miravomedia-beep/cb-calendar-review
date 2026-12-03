/**
 * Clinician Bridges calendar — live responses backend.
 * Standalone Apps Script project, bound by ID to the Google Sheet
 * "Clinician Bridges — Calendar Responses (live)", then Deploy → New deployment →
 * Web app · Execute as: Me · Who has access: Anyone.
 */
const SHEET_NAME = 'Responses';
const NOTIFY_EMAIL = 'dennis@miravo.uk';
const HEADERS = ['Item ID', 'Type', 'Date', 'Title', 'Status', 'Note / answer', 'Reviewer', 'Updated (IST)'];

const SPREADSHEET_ID = '1YtED7Es0g37ur9ErNDzwpNcc7xSBHWoOpa5RWBlXEm8';

function ss_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function sheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME, 0);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#f3f3f3');
    sh.setColumnWidth(4, 360);
    sh.setColumnWidth(6, 360);
  }
  return sh;
}

function clean_(v) {
  let s = String(v == null ? '' : v).slice(0, 4000);
  if (/^[=+\-@']/.test(s)) s = "'" + s; // keep text as text, never a formula
  return s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const values = sheet_().getDataRange().getValues();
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
  lock.waitLock(15000);
  try {
    const data = JSON.parse(e.postData.contents);
    const sh = sheet_();
    const values = sh.getDataRange().getValues();
    const ids = values.map(function (r) { return String(r[0]); });
    const now = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm');
    const reviewer = clean_(data.reviewer || '(no name)');

    (data.items || []).slice(0, 100).forEach(function (it) {
      const id = String(it.id || '').slice(0, 20);
      if (!/^[a-z0-9]+$/i.test(id)) return;
      const row = [id, clean_(it.type), "'" + clean_(it.date), clean_(it.title), clean_(it.status), clean_(it.note), reviewer, "'" + now];
      const i = ids.indexOf(id);
      if (i > 0) sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
      else { sh.appendRow(row); ids.push(id); }
    });

    if (data.notify) {
      const counts = data.counts || {};
      MailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: 'Clinician Bridges calendar — ' + reviewer + ' finished reviewing',
        body: reviewer + ' has finished reviewing the calendar.\n\n' +
          'Feed posts: ' + (counts.approved || 0) + ' approved, ' + (counts.changes || 0) + ' need changes, ' +
          (counts.rejected || 0) + ' rejected, ' + (counts.none || 0) + ' not reviewed.\n\n' +
          'Every answer is in the sheet: ' + ss_().getUrl() + '\n' +
          'and on the review page itself.'
      });
    }
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
