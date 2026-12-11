// Google Apps Script: เก็บข้อมูลของเว็บเครื่องมือแพทย์ไว้ใน Google Sheet
// วิธีใช้: เปิด Google Sheet ใหม่ > ส่วนขยาย > Apps Script > วางโค้ดนี้ > ตั้งค่า KEY
// จากนั้น ทำให้ใช้งานได้ (Deploy) > Web app > Execute as: Me > Who has access: Anyone
const KEY = 'ตั้งรหัสลับของคุณที่นี่';

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('data') || ss.insertSheet('data');
}
function doGet(e) {
  if (e.parameter.key !== KEY) return out({ error: 'key' });
  const rows = sheet().getDataRange().getValues(), o = {};
  rows.forEach(r => { if (r[0]) { try { o[r[0]] = JSON.parse(r[1]); } catch (x) {} } });
  return out(o);
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.key !== KEY) return out({ error: 'key' });
    const s = sheet(), rows = s.getDataRange().getValues(), idx = {};
    rows.forEach((r, i) => { if (r[0]) idx[r[0]] = i + 1; });
    for (const k in b.data) {
      const j = JSON.stringify(b.data[k]);
      if (idx[k]) s.getRange(idx[k], 2).setValue(j);
      else { s.appendRow([k, j]); idx[k] = s.getLastRow(); }
    }
    return out({ ok: true });
  } finally { lock.releaseLock(); }
}
