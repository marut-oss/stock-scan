/**
 * สแกน Serial สต็อก -> Google Sheet
 * วางไฟล์นี้ใน Apps Script ของ Google Sheet (ส่วนขยาย > Apps Script)
 * แล้วเพิ่มไฟล์ HTML ชื่อ "index" วางโค้ดจาก index.html
 */
const SHEET_NAME = 'Serial';
const HEADERS = ['Serial', 'สินค้า', 'ที่เก็บ', 'จำนวน', 'ผู้สแกน', 'เวลา', 'หมายเหตุ', 'ID'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('สแกน Serial สต็อก')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

/** เพิ่ม 1 แถว (เรียกจากหน้าเว็บ) */
function addRow(r) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_();
    // กันซ้ำจากการส่งซ้ำ (ID เดิม)
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, 8, last - 1, 1).getValues().flat();
      if (ids.indexOf(r.id) !== -1) return { ok: true, dup: true };
    }
    // ใส่ ' นำหน้าเพื่อให้ Serial เป็นข้อความ (ไม่เสียเลข 0 ข้างหน้า / ไม่กลายเป็นเลขยกกำลัง)
    sh.appendRow(["'" + r.serial, r.item || '', r.loc || '', Number(r.qty) || 1, r.who || '', r.t || '', r.note || '', r.id]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** รายการ Serial ทั้งหมด สำหรับเช็คซ้ำ */
function listSerials() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 1).getDisplayValues().flat().filter(String);
}

/** ลบแถวตาม ID */
function deleteRow(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet_();
    const last = sh.getLastRow();
    if (last < 2) return false;
    const ids = sh.getRange(2, 8, last - 1, 1).getValues().flat();
    const i = ids.indexOf(id);
    if (i === -1) return false;
    sh.deleteRow(i + 2);
    return true;
  } finally {
    lock.releaseLock();
  }
}

/** รับข้อมูลจากหน้าเว็บที่โฮสต์ที่อื่น (เช่น GitHub Pages) */
function doPost(e) {
  const r = JSON.parse(e.postData.contents);
  const out = r.action === 'delete' ? deleteRow(r.id) : addRow(r);
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
