// เปิดจากชีตรายชื่อแขกในเมนู ส่วนขยาย > Apps Script แล้วเรียก setup หนึ่งครั้ง
function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book || !book.getSheetByName("RSVP") || book.getSheetByName("RSVP").getRange("G1").getValue() !== "รหัสรายการ") throw Error("กรุณาเปิดจากชีตตอบรับ Aoey & Arm");
  PropertiesService.getScriptProperties().setProperty("BOOK",book.getId());
}

function doPost(e) {
  const respond = ok => ContentService.createTextOutput(JSON.stringify({ok})).setMimeType(ContentService.MimeType.JSON);
  const lock = LockService.getScriptLock();
  try {
    if (!e.postData || e.postData.length > 10000) return respond(false);
    const p = JSON.parse(e.postData.contents);
    if (!p || typeof p.id !== 'string' || !/^[0-9a-f-]{36}$/.test(p.id) ||
        !['yes','no'].includes(p.attend)) return respond(false);
    const yes = p.attend === 'yes';
    const count = yes ? Number(p.count) : 0;
    if (yes && (!Number.isInteger(count) || count < 1 || count > 30)) return respond(false);
    function clean(v,n) {
      if (v == null) return '';
      if (typeof v !== 'string' || v.length > n) throw Error('Invalid input');
      const s = v.trim();
      return /^[=+@-]/.test(s) ? "'"+s : s;
    }
    const name = clean(p.who,90);
    if (!name) return respond(false);
    const row = [new Date(),name,yes?'ร่วมงาน':'ไม่สะดวก',count,yes?clean(p.food,200):'',clean(p.note,500),p.id];
    if (!lock.tryLock(8000)) return respond(false);
    const sheet = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('BOOK')).getSheetByName('RSVP');
    const last = sheet.getLastRow();
    if (last > 1 && sheet.getRange(2,7,last-1,1).createTextFinder(p.id).matchEntireCell(true).findNext()) return respond(true);
    sheet.appendRow(row);
    SpreadsheetApp.flush();
    return respond(true);
  } catch (_) {return respond(false)}
  finally {if (lock.hasLock()) lock.releaseLock()}
}