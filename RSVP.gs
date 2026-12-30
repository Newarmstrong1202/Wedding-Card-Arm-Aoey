// Aoey & Arm • Run setup once as the owner, then deploy as a web app.
function setup() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('BOOK');
  if (!id) {
    const book = SpreadsheetApp.create('Aoey & Arm • ตอบรับงานแต่ง 20 มีนาคม 2570');
    book.setSpreadsheetTimeZone('Asia/Bangkok');
    const tab = book.getSheets()[0].setName('RSVP');
    tab.appendRow(['เวลาประเทศไทย','ชื่อผู้ตอบ','การตอบรับ','จำนวนคน','ข้อจำกัดด้านอาหาร','ข้อความถึงบ่าวสาว','รหัสรายการ']);
    tab.getRange('A1:G1').setBackground('#82482f').setFontColor('white').setFontWeight('bold');
    tab.setFrozenRows(1);
    tab.setColumnWidths(1,6,190);
    tab.setColumnWidths(5,2,300);
    tab.getRange('A2:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
    tab.hideColumns(7);
    const report = book.insertSheet('สรุป');
    report.getRange('A1:B4').setValues([['Aoey & Arm','จำนวน'],['ผู้ร่วมงานรวม (คน)','=SUM(RSVP!D2:D)'],['ตอบรับ (รายการ)','=COUNTIF(RSVP!C2:C,"ร่วมงาน")'],['ไม่สะดวก (รายการ)','=COUNTIF(RSVP!C2:C,"ไม่สะดวก")']]);
    report.setColumnWidth(1,230);
    report.getRange('A1:B1').setBackground('#f8cbd7').setFontWeight('bold');
    id = book.getId();
    props.setProperty('BOOK',id);
  }
  console.log(SpreadsheetApp.openById(id).getUrl());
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