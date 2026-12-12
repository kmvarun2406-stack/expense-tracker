// Paste into Extensions > Apps Script of a Google Sheet. Deploy as Web app:
// Execute as: Me, Who has access: Anyone. Change SECRET before deploying.
// Sheet columns (row 1 headers): id | date | amount | category | note | account
const SECRET = 'change-me-to-a-long-random-string';

const out = s => ContentService.createTextOutput(s);
const sheet = () => SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
const tz = () => Session.getScriptTimeZone();
const ymd = v => v instanceof Date ? Utilities.formatDate(v, tz(), 'yyyy-MM-dd') : String(v);

// POST {secret, action?: 'add'|'delete', id?, amount, cat?, note?, date?, acc?}
// The Back Tap Shortcut sends only secret, amount, cat (and maybe note): id and date are filled in here.
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (d.secret !== SECRET) return out('denied');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet();
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
    if (d.action === 'delete') {
      const i = ids.indexOf(String(d.id));
      if (i >= 0) sh.deleteRow(i + 2);
      return out('ok'); // already gone counts as done
    }
    const amount = parseFloat(d.amount);
    if (!(amount > 0)) return out('bad amount');
    if (d.id && ids.includes(String(d.id))) return out('ok'); // retry of a send that already landed
    const date = /^\d{4}-\d{2}-\d{2}$/.test(d.date) ? d.date : ymd(new Date());
    // "'" keeps the date as text so the sheet's locale can't reformat it
    sh.appendRow([d.id || Utilities.getUuid(), "'" + date, amount, d.cat || 'Other', d.note || '', d.acc || '']);
    return out('ok');
  } finally {
    lock.releaseLock();
  }
}

// GET ?secret=... returns every expense as JSON, for the app.
function doGet(e) {
  if (e.parameter.secret !== SECRET) return out('denied');
  const sh = sheet();
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues() : [];
  const data = rows.filter(r => r[0] !== '').map(r =>
    ({ id: String(r[0]), date: ymd(r[1]), amount: Number(r[2]), cat: String(r[3]), note: String(r[4]), acc: String(r[5]) }));
  return out(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}