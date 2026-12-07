/**
 * B ♥ S Wedding — เก็บคำตอบ RSVP ลง Google Sheet และส่งคำอวยพรกลับไปแสดงบนการ์ด
 * วิธีติดตั้งดูที่ README.md ในโฟลเดอร์เดียวกัน
 */
var SHEET_NAME = 'RSVP';
var HEADERS = ['เวลา', 'ชื่อ', 'มาร่วมงาน', 'ฝ่าย', 'มากับ', 'จำนวน (คน)', 'อาหารที่ทานไม่ได้', 'คำอวยพร', 'time', 'ชื่อผู้ติดตาม'];

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  /* ชีตเก่าที่ยังไม่มีคอลัมน์ "ชื่อผู้ติดตาม" ให้เติมหัวคอลัมน์ให้ */
  else if (sh.getRange(1, HEADERS.length).getValue() === '') sh.getRange(1, HEADERS.length).setValue(HEADERS[HEADERS.length - 1]);
  return sh;
}

/* ---------- Wedding Gift: สลิปโอนเงิน ---------- */
var GIFT_SHEET = 'Gift';
var GIFT_HEADERS = ['เวลา', 'ชื่อผู้โอน', 'จำนวนเงิน (บาท)', 'สลิป', 'time'];
var SLIP_FOLDER = 'BS Wedding - สลิปของขวัญ';

function giftSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(GIFT_SHEET) || ss.insertSheet(GIFT_SHEET);
  if (sh.getLastRow() === 0) sh.appendRow(GIFT_HEADERS);
  return sh;
}

function slipFolder_() {
  var it = DriveApp.getFoldersByName(SLIP_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(SLIP_FOLDER);
}

/* กด Run ฟังก์ชันนี้ 1 ครั้งในหน้า Apps Script เพื่อกดอนุญาตให้สคริปต์เข้าถึง Google Drive */
function authorize() { slipFolder_(); giftSheet_(); }

function saveGift_(d) {
  var mime = /^image\/(jpeg|png|webp)$/.test(d.mime) ? d.mime : 'image/jpeg';
  var bytes = Utilities.base64Decode(String(d.slip || ''));
  if (!bytes.length || bytes.length > 8 * 1024 * 1024) throw new Error('bad slip');
  var name = clean_(d.name, 60);
  var stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HHmmss');
  var fileName = stamp + ' ' + name.replace(/[\\\/:*?"<>|']/g, '') + '.' + mime.split('/')[1].replace('jpeg', 'jpg');
  var file = slipFolder_().createFile(Utilities.newBlob(bytes, mime, fileName));
  var amount = Number(String(d.amount || '').replace(/[^\d.]/g, ''));
  giftSheet_().appendRow([new Date(), name, amount || '', file.getUrl(), Date.now()]);
}

function clean_(v, max) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, max); }

function doPost(e) {
  var d = JSON.parse(e.postData.contents || '{}');
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (d.type === 'gift') { saveGift_(d); return json_({ ok: true }); }
    sheet_().appendRow([
      new Date(), clean_(d.name, 60), d.attend === 'yes' ? 'มา' : 'ไม่มา', clean_(d.side, 10), clean_(d.party, 10),
      Number(d.guests) || 0, clean_(d.diet, 200), clean_(d.wish, 300), Date.now(), clean_(d.companions, 500)
    ]);
  } catch (err) {
    return json_({ ok: false });
  } finally { lock.releaseLock(); }
  return json_({ ok: true });
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ส่งกลับเฉพาะข้อมูลที่แสดงบนการ์ด (ไม่ส่งชื่อผู้ติดตามและข้อมูลอาหาร) */
function doGet() {
  var values = sheet_().getDataRange().getValues().slice(1);
  var rows = values.map(function (r) {
    return { name: r[1], attend: r[2] === 'มา' ? 'yes' : 'no', side: r[3], guests: r[5], wish: r[7], time: r[8] };
  });
  return json_({ rows: rows, gift: true });
}
