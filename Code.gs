/**
 * CONNEXTOR INNO WORKSHOP : API สำหรับบันทึกงานกลุ่ม
 * Backend : Google Apps Script + Google Sheet
 *
 * ชีตที่ใช้
 *   Data    เก็บข้อมูลฉบับล่าสุด (JSON) ที่เซลล์ A2
 *   History เก็บประวัติการบันทึกทุกครั้ง
 *
 * การตั้งค่า
 *   1. รันฟังก์ชัน setup() หนึ่งครั้ง เพื่อสร้างชีต
 *   2. ตั้งรหัสแก้ไขใน Project Settings > Script properties ชื่อ EDIT_PIN
 *   3. Deploy > New deployment > Web app
 *      Execute as: Me  /  Who has access: Anyone
 */

const SHEET_DATA = 'Data';
const SHEET_HISTORY = 'History';
const MAX_HISTORY = 200;

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let d = ss.getSheetByName(SHEET_DATA);
  if (!d) d = ss.insertSheet(SHEET_DATA);
  d.getRange('A1:C1').setValues([['json', 'updatedAt', 'updatedBy']]).setFontWeight('bold');
  let h = ss.getSheetByName(SHEET_HISTORY);
  if (!h) h = ss.insertSheet(SHEET_HISTORY);
  h.getRange('A1:D1').setValues([['timestamp', 'editor', 'note', 'json']]).setFontWeight('bold');
  h.setFrozenRows(1);
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('EDIT_PIN')) props.setProperty('EDIT_PIN', 'change-me');
  return 'setup complete';
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'get';
  try {
    if (action === 'get') return json_(getData_());
    if (action === 'history') return json_(getHistory_(Number(e.parameter.limit) || 20));
    if (action === 'version') return json_(getVersion_(Number(e.parameter.row)));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

/** รับ POST แบบ text/plain เพื่อเลี่ยง CORS preflight */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse(e.postData.contents || '{}');
    if (body.action === 'checkPin') return json_({ ok: checkPin_(body.pin) });
    if (!checkPin_(body.pin)) return json_({ ok: false, error: 'รหัสแก้ไขไม่ถูกต้อง' });
    if (body.action === 'save') return json_(saveData_(body.data, body.editor, body.note));
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function checkPin_(pin) {
  const real = PropertiesService.getScriptProperties().getProperty('EDIT_PIN');
  return !!real && String(pin || '') === real;
}

function getData_() {
  const sh = sheet_(SHEET_DATA);
  const v = sh.getRange('A2:C2').getValues()[0];
  if (!v[0]) return { ok: true, data: null };
  return { ok: true, data: JSON.parse(v[0]), updatedAt: v[1], updatedBy: v[2] };
}

function saveData_(data, editor, note) {
  if (!data || typeof data !== 'object') throw new Error('ไม่มีข้อมูล');
  const text = JSON.stringify(data);
  if (text.length > 45000) throw new Error('ข้อมูลยาวเกินขนาดเซลล์');
  const now = new Date();
  const who = String(editor || '').slice(0, 100);
  sheet_(SHEET_DATA).getRange('A2:C2').setValues([[text, now, who]]);
  const h = sheet_(SHEET_HISTORY);
  h.appendRow([now, who, String(note || '').slice(0, 300), text]);
  const extra = h.getLastRow() - 1 - MAX_HISTORY;
  if (extra > 0) h.deleteRows(2, extra);
  return { ok: true, updatedAt: now, updatedBy: who };
}

function getHistory_(limit) {
  const h = sheet_(SHEET_HISTORY);
  const last = h.getLastRow();
  if (last < 2) return { ok: true, items: [] };
  const n = Math.min(limit, last - 1);
  const start = last - n + 1;
  const rows = h.getRange(start, 1, n, 3).getValues();
  const items = rows.map((r, i) => ({ row: start + i, timestamp: r[0], editor: r[1], note: r[2] })).reverse();
  return { ok: true, items: items };
}

function getVersion_(row) {
  const h = sheet_(SHEET_HISTORY);
  if (!row || row < 2 || row > h.getLastRow()) throw new Error('ไม่พบฉบับที่ต้องการ');
  return { ok: true, data: JSON.parse(h.getRange(row, 4).getValue()) };
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('ไม่พบชีต ' + name + ' กรุณารัน setup()');
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
