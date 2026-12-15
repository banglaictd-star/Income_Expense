/*
 Google Sheet connection instructions:
 1) Open a new Google Sheet > Extensions > Apps Script > paste this code and Save.
 2) Deploy > New deployment > Type: Web app
    Execute as: Me | Who has access: Anyone > Deploy > copy the Web app URL (ends with /exec).
 3) In the website, click "Google Sheet", paste the URL and Save.
 4) If you change the code, deploy again as a New version.

 SECURITY: change SECRET below to your own long secret text BEFORE deploying, and enter the
 same text in the website (Google Sheet button > Secret key). Requests without the correct
 key are rejected, so only people who have the key can read or write your sheet.
 Keep the Google Sheet itself private (do not share it publicly).
*/
const SECRET = 'CHANGE-THIS-TO-YOUR-OWN-SECRET';
const SHEET = 'Entries';
const HEAD = ['id','year','month','category','item','qty','rate','amount','date','updated'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) { sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    if (!body.key || body.key !== SECRET) return ContentService.createTextOutput('unauthorized');
    const ops = body.ops || [];
    const sh = sheet_();
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
    ops.forEach(o => {
      if (o.type === 'upsert') {
        const r = o.row, vals = [r.id, r.year, r.month, r.category, r.item, r.qty, r.rate, r.amount, r.date, new Date()];
        const i = ids.indexOf(String(r.id));
        if (i >= 0) sh.getRange(i + 2, 1, 1, vals.length).setValues([vals]);
        else { sh.appendRow(vals); ids.push(String(r.id)); }
      } else if (o.type === 'delete') {
        const i = ids.indexOf(String(o.id));
        if (i >= 0) { sh.deleteRow(i + 2); ids.splice(i, 1); }
      }
    });
    return ContentService.createTextOutput('ok');
  } finally { lock.releaseLock(); }
}

function doGet(e) {
  if (!e || !e.parameter || e.parameter.key !== SECRET)
    return ContentService.createTextOutput(JSON.stringify({ error: 'unauthorized' })).setMimeType(ContentService.MimeType.JSON);
  const sh = sheet_(), v = sh.getDataRange().getValues(), h = v.shift();
  const rows = v.map(r => { const o = {}; h.forEach((k, i) => o[k] = (r[i] instanceof Date && k === 'date') ? Utilities.formatDate(r[i], 'UTC', 'yyyy-MM-dd') : r[i]); return o; });
  return ContentService.createTextOutput(JSON.stringify({ rows })).setMimeType(ContentService.MimeType.JSON);
}
