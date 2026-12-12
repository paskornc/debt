/**
 * สมุดลูกหนี้ — ฐานข้อมูลบน Google Sheet (Google Apps Script)
 * วิธีใช้: ดูไฟล์ SETUP.md
 *
 * โครงสร้างชีต "data": แถวละ 1 เอกสาร
 *   A = ชื่อคอลเลกชัน, B = id, C = เวลาแก้ไข (ms), D.. = ข้อมูล JSON (แบ่งก้อนละไม่เกิน 40,000 ตัวอักษร)
 * ความปลอดภัย: ทุกคำขอต้องมีคีย์ลับ (Script property: KEY) ตรงกัน
 */
var SHEET_NAME = 'data';
var CHUNK = 40000;
var MAX_CHUNKS = 40;           // ~1.6 ล้านตัวอักษรต่อเอกสาร
var FIRST_DATA_COL = 4;        // คอลัมน์ D

/** รันครั้งเดียวตอนติดตั้ง: สร้างชีตและคีย์ลับ แล้วดูคีย์ใน "บันทึกการทำงาน" (Execution log) */
function setup() {
  var sh = sheet_();
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty('KEY', key);
  }
  Logger.log('คีย์ลับของคุณ (คัดลอกไปใส่ในแอป): ' + key);
  return key;
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, 3).setValues([['collection', 'id', 'updated']]);
    sh.setFrozenRows(1);
  }
  var need = FIRST_DATA_COL - 1 + MAX_CHUNKS;
  if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return out_({ ok: true, app: 'สมุดลูกหนี้', msg: 'API พร้อมใช้งาน (ต้องใช้ POST พร้อมคีย์)' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }
  var key = PropertiesService.getScriptProperties().getProperty('KEY');
  if (!key || !req || req.key !== key) return out_({ ok: false, error: 'unauthorized' });
  var lock = LockService.getScriptLock();
  try { lock.waitLock(25000); } catch (err) { return out_({ ok: false, error: 'busy' }); }
  try {
    if (req.action === 'ping') return out_({ ok: true, now: Date.now() });
    if (req.action === 'ops') return out_(applyOps_(req.ops || []));
    if (req.action === 'list') return out_(list_(+req.since || 0));
    return out_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/** ดัชนีแถว: { "col\u0001id": rowNumber } */
function index_(sh) {
  var last = sh.getLastRow(), map = {};
  if (last < 2) return map;
  var v = sh.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < v.length; i++) map[v[i][0] + '\u0001' + v[i][1]] = i + 2;
  return map;
}

function applyOps_(ops) {
  var sh = sheet_(), map = index_(sh), now = Date.now(), n = 0;
  var dels = [];
  for (var i = 0; i < ops.length; i++) {
    var o = ops[i];
    if (!o || !o.col || !o.id) continue;
    var k = o.col + '\u0001' + o.id;
    if (o.op === 'set') {
      var json = JSON.stringify(o.data == null ? {} : o.data);
      var chunks = [];
      for (var p = 0; p < json.length; p += CHUNK) chunks.push(json.substr(p, CHUNK));
      if (chunks.length > MAX_CHUNKS) return { ok: false, error: 'too_large:' + o.col + '/' + o.id };
      var row = map[k];
      if (!row) { row = sh.getLastRow() + 1; map[k] = row; }
      var vals = [o.col, o.id, now].concat(chunks);
      while (vals.length < FIRST_DATA_COL - 1 + MAX_CHUNKS) vals.push('');
      if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), Math.max(100, row - sh.getMaxRows()));
      var rg = sh.getRange(row, 1, 1, vals.length);
      rg.setNumberFormat('@');      // เก็บเป็นข้อความล้วน ป้องกัน Sheets แปลงเป็นตัวเลข/สูตร
      rg.setValues([vals]);
      n++;
    } else if (o.op === 'del') {
      if (map[k]) dels.push(map[k]);
      delete map[k];
      n++;
    }
  }
  dels.sort(function (a, b) { return b - a; });
  for (var d = 0; d < dels.length; d++) sh.deleteRow(dels[d]);
  return { ok: true, now: now, applied: n };
}

/** คืนเอกสารที่แก้ไขหลัง since + รายชื่อ id ทั้งหมด (ใช้ตรวจเอกสารที่ถูกลบ) */
function list_(since) {
  var sh = sheet_(), last = sh.getLastRow(), now = Date.now();
  if (last < 2) return { ok: true, now: now, docs: [], ids: [] };
  var head = sh.getRange(2, 1, last - 1, 3).getValues();
  var ids = [], docs = [];
  for (var i = 0; i < head.length; i++) {
    ids.push([head[i][0], head[i][1]]);
    if (+head[i][2] > since) {
      var cells = sh.getRange(i + 2, FIRST_DATA_COL, 1, MAX_CHUNKS).getValues()[0];
      var json = '';
      for (var c = 0; c < cells.length && cells[c] !== ''; c++) json += cells[c];
      var data = null;
      try { data = JSON.parse(json); } catch (e) { data = null; }
      if (data !== null) docs.push({ col: head[i][0], id: String(head[i][1]), u: +head[i][2], data: data });
    }
  }
  return { ok: true, now: now, docs: docs, ids: ids };
}

/** เมนู "สมุดลูกหนี้" บนชีต: สร้างตารางสรุปลูกหนี้ที่อ่านง่าย (อ่านอย่างเดียว ไม่ซิงก์กลับ) */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('สมุดลูกหนี้').addItem('สร้างตารางสรุปลูกหนี้', 'buildSummary').addToUi();
}

function buildSummary() {
  var sh = sheet_(), last = sh.getLastRow();
  var rows = [['ชื่อ', 'ยอดหลักตั้งต้น', 'ดอกเบี้ย %', 'วันครบกำหนด', 'เริ่มเดือน', 'โทร', 'สถานะ', 'จำนวนการจ่าย', 'ยอดที่จ่ายรวม', 'หมายเหตุ']];
  if (last >= 2) {
    var all = list_(0).docs;
    for (var i = 0; i < all.length; i++) {
      if (all[i].col !== 'debtors') continue;
      var d = all[i].data, pay = d.payments || [], sum = 0;
      for (var p = 0; p < pay.length; p++) sum += +pay[p].amount || 0;
      rows.push([d.name || '', +d.principal || 0, d.rate == null ? 10 : d.rate, d.dueDay || '', d.startMonth || '', d.phone || '', d.active === false ? 'ปิด' : 'ใช้งาน', pay.length, sum, d.note || '']);
    }
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ss.getSheetByName('สรุปลูกหนี้') || ss.insertSheet('สรุปลูกหนี้');
  s.clear();
  s.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  s.setFrozenRows(1);
  s.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
}
