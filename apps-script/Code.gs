// สคริปต์รับข้อมูลจากฟอร์มขอใบกำกับภาษี แล้วเขียนลงชีตแรกของ Google Sheet นี้
// วิธีใช้: เปิด Google Sheet > Extensions > Apps Script > วางโค้ดนี้ > Deploy > New deployment > Web app
//   Execute as: Me   /   Who has access: Anyone

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    var name = String(d.name || '').trim();
    var address = String(d.address || '').trim();
    var tax = String(d.tax || '').replace(/\D/g, '');

    // ตรวจซ้ำฝั่งเซิร์ฟเวอร์ (กันคนยิงตรงเข้ามาโดยไม่ผ่านหน้าฟอร์ม)
    if (!name || !address || tax.length !== 13) return reply_({ ok: false, error: 'invalid' });
    if (name.length > 200 || address.length > 500) return reply_({ ok: false, error: 'too long' });

    var lock = LockService.getScriptLock();
    lock.waitLock(10000); // กันหลายคนส่งพร้อมกันแล้วเขียนทับกัน
    try {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
      var row = sheet.getLastRow() + 1;
      var time = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
      // ตั้งเป็นข้อความ (@) เพื่อไม่ให้ชีตตัดเลข 0 หน้าเลขภาษี หรือแปลงข้อความเป็นสูตร
      sheet.getRange(row, 1, 1, 4).setNumberFormat('@').setValues([[time, name, address, tax]]);
    } finally {
      lock.releaseLock();
    }
    return reply_({ ok: true });
  } catch (err) {
    return reply_({ ok: false, error: 'server error' });
  }
}

// เปิด URL ของสคริปต์ในเบราว์เซอร์ตรงๆ จะเห็นข้อความนี้ เอาไว้เช็กว่าติดตั้งสำเร็จ
function doGet() {
  return reply_({ ok: true, message: 'tax invoice endpoint is running' });
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
