/**
 * Wedding wishes wall: Google Sheet backend (free).
 * 1. Create a Google Sheet, then open Extensions > Apps Script.
 * 2. Paste this whole file, then Save.
 * 3. Deploy > New deployment > Web app.
 *    Execute as: Me.  Who has access: Anyone.  Click Deploy and allow access.
 * 4. Copy the Web app URL (ends with /exec) and put it in config.json as "wishesApi".
 * Every wish appears as a new row in the sheet. Delete a row to hide that wish.
 */
const SHEET_NAME = 'Wishes';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['time', 'name', 'going', 'count', 'wish']);
  }
  return sh;
}

function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const list = rows
    .filter(r => r[1])
    .slice(-300)
    .map(r => ({ t: new Date(r[0]).getTime(), name: String(r[1]), going: String(r[2]), count: Number(r[3]) || 0, wish: String(r[4]) }));
  return ContentService.createTextOutput(JSON.stringify(list)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const clean = (v, n) => String(v || '').replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n);
    const name = clean(d.name, 60);
    if (!name) return out_({ ok: false });
    sheet_().appendRow([new Date(), name, d.going === 'yes' ? 'yes' : 'no', Math.max(0, Math.min(20, Number(d.count) || 0)), clean(d.wish, 500)]);
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
