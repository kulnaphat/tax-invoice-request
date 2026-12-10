// สคริปต์รับข้อมูลจากฟอร์มขอใบกำกับภาษี แล้วเขียนลงแท็บ "คำขอใบกำกับภาษี" ของ Google Sheet นี้
// และสร้างแท็บ "สรุปที่อยู่" (ที่อยู่ต่อกันเป็นบรรทัดเดียว) ด้วยสูตรที่ดึงจากแท็บหลักให้อัตโนมัติ
// (ถ้ายังไม่มีแท็บเหล่านี้ สคริปต์จะสร้างให้เองพร้อมหัวคอลัมน์)
// วิธีใช้: เปิด Google Sheet > Extensions > Apps Script > วางโค้ดนี้ > Deploy > Manage deployments
//   > แก้ deployment เดิม > Version: New version > Deploy   (URL เดิมใช้ต่อได้)

var VERSION = 3;
var SHEET_NAME = 'คำขอใบกำกับภาษี';
var HEADERS = [
  'เวลาที่ส่ง', 'ชื่อ', 'เบอร์โทรศัพท์', 'เลขประจำตัวผู้เสียภาษี',
  'ใบกำกับ-เลขที่', 'ใบกำกับ-ถนน', 'ใบกำกับ-ตำบล/แขวง', 'ใบกำกับ-อำเภอ/เขต', 'ใบกำกับ-จังหวัด', 'ใบกำกับ-รหัสไปรษณีย์',
  'จัดส่งเอกสารที่เดียวกับใบกำกับ?',
  'จัดส่ง-เลขที่', 'จัดส่ง-ถนน', 'จัดส่ง-ตำบล/แขวง', 'จัดส่ง-อำเภอ/เขต', 'จัดส่ง-จังหวัด', 'จัดส่ง-รหัสไปรษณีย์'
];
var ADDR_KEYS = ['no', 'road', 'subdistrict', 'district', 'province', 'zip'];

var SUMMARY_NAME = 'สรุปที่อยู่';
var SUMMARY_HEADERS = ['ลำดับ', 'ชื่อ', 'เลขประจำตัวผู้เสียภาษี', 'ที่อยู่ใบกำกับภาษี', 'ที่อยู่จัดส่งเอกสาร', 'เบอร์โทรศัพท์'];

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);

    // ตรวจซ้ำฝั่งเซิร์ฟเวอร์ (กันคนยิงตรงเข้ามาโดยไม่ผ่านหน้าฟอร์ม)
    var name = clean_(d.name, 200);
    var phone = String(d.phone || '').replace(/\D/g, '');
    var tax = String(d.tax || '').replace(/\D/g, '');
    if (!name) return reply_({ ok: false, error: 'invalid name' });
    if (phone.length < 9 || phone.length > 10) return reply_({ ok: false, error: 'invalid phone' });
    if (tax.length !== 13) return reply_({ ok: false, error: 'invalid tax' });

    var same = d.sameAddress === true;
    var inv = readAddress_(d.invoice);
    var del = same ? inv : readAddress_(d.delivery); // ถ้าติ๊ก "ที่เดียวกัน" ใช้ที่อยู่ใบกำกับภาษี
    if (!inv || !del) return reply_({ ok: false, error: 'invalid address' });

    var time = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    var row = [time, name, phone, tax]
      .concat(ADDR_KEYS.map(function (k) { return inv[k]; }))
      .concat([same ? 'ใช่' : 'ไม่ใช่'])
      .concat(ADDR_KEYS.map(function (k) { return del[k]; }));

    var lock = LockService.getScriptLock();
    lock.waitLock(10000); // กันหลายคนส่งพร้อมกันแล้วเขียนทับกัน
    try {
      var sheet = getSheet_();
      var r = sheet.getLastRow() + 1;
      // ตั้งเป็นข้อความ (@) เพื่อไม่ให้ชีตตัดเลข 0 หน้าเบอร์/เลขภาษี หรือแปลงข้อความเป็นสูตร
      sheet.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]);
    } finally {
      lock.releaseLock();
    }

    // ถ้ายังไม่มีแท็บสรุปที่อยู่ ให้สร้าง (ถ้าสร้างไม่ได้ ก็ไม่กระทบการบันทึกข้อมูลลูกค้า)
    try { getSummarySheet_(); } catch (e2) {}

    return reply_({ ok: true });
  } catch (err) {
    return reply_({ ok: false, error: 'server error' });
  }
}

// เปิด URL ของสคริปต์ในเบราว์เซอร์ตรงๆ จะเห็นข้อความนี้ เอาไว้เช็กว่าติดตั้งเวอร์ชันล่าสุดแล้ว
function doGet() {
  return reply_({ ok: true, version: VERSION, message: 'tax invoice endpoint is running' });
}

// รันฟังก์ชันนี้ครั้งเดียวจากหน้า Apps Script (เลือก setupSummary > Run) เพื่อสร้างแท็บ "สรุปที่อยู่" ทันที
// โดยไม่ต้องรอให้มีคนส่งฟอร์ม (ถ้ามีแท็บอยู่แล้วจะไม่ทำอะไร)
function setupSummary() {
  getSheet_();
  getSummarySheet_();
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setNumberFormat('@').setValues([HEADERS])
      .setFontWeight('bold').setBackground('#e6f6ee');
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, HEADERS.length, 140);
    sheet.setColumnWidth(1, 150);
  }
  return sheet;
}

// แท็บสรุป: ลำดับ | ชื่อ | เลขประจำตัวผู้เสียภาษี | ที่อยู่ใบกำกับภาษี | ที่อยู่จัดส่งเอกสาร | เบอร์โทรศัพท์
// ใช้สูตร ARRAYFORMULA แถวเดียว ดึงจากแท็บหลักทุกแถว (เพิ่ม/แก้/ลบในแท็บหลักแล้วแท็บนี้ตามเอง)
// ที่อยู่ต่อกันเป็น: เลขที่ ถนน ตำบล อำเภอ จังหวัด รหัสไปรษณีย์ (ช่องที่เป็น "-" จะข้าม)
function getSummarySheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SUMMARY_NAME);
  if (sheet) return sheet;

  sheet = ss.insertSheet(SUMMARY_NAME);
  var src = "'" + SHEET_NAME + "'!";
  var ref = function (col) { return src + col + '2:' + col; };
  var nameRef = ref('B');

  // ต่อช่องที่อยู่ตามคอลัมน์ที่ให้มา คั่นด้วยเว้นวรรค ข้ามช่องที่เป็น "-"
  var joinAddr = function (cols) {
    var parts = cols.map(function (c, i) {
      var r = ref(c);
      return 'IF(' + r + '="-","",' + r + (i < cols.length - 1 ? '&" "' : '') + ')';
    });
    return '=ARRAYFORMULA(IF(LEN(' + nameRef + ')=0,"",TRIM(' + parts.join('&') + ')))';
  };
  var pick = function (col) {
    return '=ARRAYFORMULA(IF(LEN(' + nameRef + ')=0,"",' + ref(col) + '))';
  };

  sheet.getRange(1, 1, 1, SUMMARY_HEADERS.length)
    .setValues([SUMMARY_HEADERS]).setFontWeight('bold').setBackground('#e6f6ee');
  sheet.getRange('A2').setFormula('=ARRAYFORMULA(IF(LEN(' + nameRef + ')=0,"",ROW(' + nameRef + ')-1))');
  sheet.getRange('B2').setFormula(pick('B'));
  sheet.getRange('C2').setFormula(pick('D'));
  sheet.getRange('D2').setFormula(joinAddr(['E', 'F', 'G', 'H', 'I', 'J']));
  sheet.getRange('E2').setFormula(joinAddr(['L', 'M', 'N', 'O', 'P', 'Q']));
  sheet.getRange('F2').setFormula(pick('C'));

  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 60);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(3, 170);
  sheet.setColumnWidth(4, 380);
  sheet.setColumnWidth(5, 380);
  sheet.setColumnWidth(6, 130);
  sheet.getRange('D:E').setWrap(true);
  return sheet;
}

function clean_(v, max) {
  var s = String(v === undefined || v === null ? '' : v).trim();
  return s.length > max ? '' : s;
}

// คืน object ที่อยู่ 6 ช่อง หรือ null ถ้ามีช่องไหนว่าง/ยาวเกิน/รหัสไปรษณีย์ไม่ถูก ("-" ใช้ได้ทุกช่อง)
function readAddress_(a) {
  if (!a) return null;
  var out = {};
  for (var i = 0; i < ADDR_KEYS.length; i++) {
    var k = ADDR_KEYS[i];
    out[k] = clean_(a[k], 200);
    if (!out[k]) return null;
  }
  if (out.zip !== '-' && !/^\d{5}$/.test(out.zip)) return null;
  return out;
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
