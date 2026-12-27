const KEY = 'CHANGE-THIS';  // आफ्नो गोप्य शब्द राख्नुहोस्
const COLS = ['id','type','date','goat','name','sex','kg','feed','feedKg','dana','water','note','thumb','photo'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const data = JSON.parse(e.postData.contents);
    if (data.key !== KEY) return out({ok:false, error:'key'});
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('Records') || ss.insertSheet('Records');
    if (sh.getLastRow() === 0) sh.appendRow(COLS);
    const ids = sh.getDataRange().getValues().map(r => r[0]);
    data.records.forEach(r => {
      if (ids.indexOf(r.id) > -1) return;
      if (r.photo && r.photo.indexOf('data:') === 0) r.photo = savePhoto(r);
      sh.appendRow(COLS.map(c => safe(r[c])));
      ids.push(r.id);
    });
    const tz = ss.getSpreadsheetTimeZone();
    const records = sh.getDataRange().getValues().slice(1).filter(r => r[0]).map(row => {
      const o = {};
      COLS.forEach((c,i) => o[c] = row[i] instanceof Date ? Utilities.formatDate(row[i], tz, 'yyyy-MM-dd') : row[i]);
      return o;
    });
    return out({ok:true, records:records});
  } finally { lock.releaseLock(); }
}
function safe(v) { v = v === undefined ? '' : String(v); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function savePhoto(r) {
  const it = DriveApp.getFoldersByName('Goat Photos');
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder('Goat Photos');
  const blob = Utilities.newBlob(Utilities.base64Decode(r.photo.split(',')[1]), 'image/jpeg', r.goat + '.jpg');
  return folder.createFile(blob).getUrl();
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
