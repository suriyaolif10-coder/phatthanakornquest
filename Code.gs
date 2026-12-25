/**
 * พัฒนากรกู้ระเบิดหนี้ (by Olifsuriya): ตัวเชื่อม Google Sheet (Google Apps Script)
 *
 * เกมอ่านทุกชีตที่ชื่อขึ้นต้นด้วย "ปี" (เช่น "ปี 60" … "ปี 70")
 * คอลัมน์ A–J: จังหวัด | อำเภอ/เขต | ปีงบประมาณ | เลขที่สัญญา | ชื่อโครงการ | ผู้เสนอ |
 *              สถานที่ดำเนินการ | จำนวนเงินกู้ | สถานะการชำระหนี้ | สถานะโครงการ
 * ผลการลงพื้นที่บันทึกในชีต "บันทึกติดตาม" (สร้างให้อัตโนมัติ)
 * หน้า "จัดการข้อมูล" ในเกม เพิ่ม/แก้ไข/ลบ แถวในแท็บปีได้ แถวที่ลบจะถูกย้ายไปแท็บ "ถังขยะ" ก่อนเสมอ
 *
 * วิธีติดตั้ง (ดู README.md):
 * 1. เปิดชีตข้อมูล > ส่วนขยาย > Apps Script
 * 2. วางไฟล์นี้เป็น Code.gs และสร้างไฟล์ HTML ชื่อ index แล้ววางเนื้อหา index.html
 * 3. ทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > เว็บแอป
 *    เรียกใช้ในฐานะ: ฉัน · ผู้ที่มีสิทธิ์เข้าถึง: เฉพาะตัวฉันเอง
 */

const DATA_SHEET_RE = /^ปี\s*\d+/;
const LOG_SHEET = 'บันทึกติดตาม';
const LOG_HEADERS = ['เวลา', 'พัฒนากร', 'รหัสอ้างอิง', 'ชีต', 'เลขที่สัญญา', 'ชื่อโครงการ', 'ตำบล',
  'ผลการลงพื้นที่', 'รหัสผล', 'จำนวนเงินที่รับ', 'วันนัดชำระ', 'บันทึก', 'EXP', 'รหัสบันทึก'];
const TRASH_SHEET = 'ถังขยะ';
const TRASH_HEADERS = ['เวลาที่ลบ', 'ผู้ลบ', 'ประเภท', 'มาจากแท็บ', 'ข้อมูลเดิม (เรียงตามคอลัมน์ของแท็บเดิม) →'];

// ต้องตรงกับ RESULTS ใน index.html
const RESULTS = {
  paid:   { label: 'รับชำระเงิน', exp: 50 },
  appt:   { label: 'นัดชำระ', exp: 30 },
  letter: { label: 'แจ้งหนังสือทวงถาม', exp: 20 },
  rs:     { label: 'เสนอปรับโครงสร้างหนี้', exp: 20 },
  visit:  { label: 'เยี่ยมติดตามกลุ่ม', exp: 15 },
  none:   { label: 'ไม่พบผู้กู้', exp: 10 },
};

// ===================== เลือกสเปรดชีต =====================
// ค่าเริ่มต้นคือชีตที่ติดตั้งโค้ดนี้ ถ้าเกมส่ง ssId มา (ชีตของอำเภออื่น) จะเปิดชีตนั้นแทน
// บัญชีที่รันสคริปต์ต้องมีสิทธิ์แก้ไขชีตนั้น
let CUR_SS = null;
function ss_() { return CUR_SS || SpreadsheetApp.getActive(); }
function use_(p) {
  const id = String((p && p.ssId) || '').trim();
  CUR_SS = null;
  if (!id) return;
  if (!/^[A-Za-z0-9_-]{20,}$/.test(id)) throw new Error('รหัสชีตไม่ถูกต้อง');
  try { CUR_SS = SpreadsheetApp.openById(id); }
  catch (err) { throw new Error('เปิดชีตนี้ไม่ได้ ตรวจว่าลิงก์ถูกต้อง และบัญชี Google นี้มีสิทธิ์แก้ไขชีตนั้น'); }
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('พัฒนากรกู้ระเบิดหนี้')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

/** สร้างชีต "บันทึกติดตาม" (เกมเรียกให้เองตอนบันทึกครั้งแรก จะรันเองก็ได้) */
function setup() { logSheet_(); }

function logSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LOG_SHEET);
    sh.appendRow(LOG_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, LOG_HEADERS.length).setFontWeight('bold').setBackground('#f3eedc');
  } else if (!sh.getRange(1, LOG_HEADERS.length).getValue()) {
    // ชีตเก่าที่ยังไม่มีคอลัมน์ "รหัสบันทึก"
    sh.getRange(1, LOG_HEADERS.length).setValue(LOG_HEADERS[LOG_HEADERS.length - 1]).setFontWeight('bold').setBackground('#f3eedc');
  }
  return sh;
}

function trashSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(TRASH_SHEET);
  if (!sh) {
    sh = ss.insertSheet(TRASH_SHEET);
    sh.appendRow(TRASH_HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, TRASH_HEADERS.length).setFontWeight('bold').setBackground('#f6d5d5');
  }
  return sh;
}

/** ส่งข้อมูลทุกสัญญา + ประวัติการติดตาม ให้เกม */
function apiLoad(p) {
  try { use_(p); } catch (err) { return { ok: false, error: err.message }; }
  const ss = ss_();
  const rows = [], sheets = [];
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (DATA_SHEET_RE.test(name)) sheets.push(name); // ส่งชื่อแท็บปีไปด้วย แม้ยังไม่มีข้อมูล
    if (!DATA_SHEET_RE.test(name) || sh.getLastRow() < 2) return;
    const v = sh.getRange(1, 1, sh.getLastRow(), Math.min(12, Math.max(10, sh.getLastColumn()))).getDisplayValues(); // A–J + K หนี้คงเหลือ, L การดำเนินคดี (ถ้ามี)
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][3]).trim() || String(v[i][4]).trim()) rows.push({ sheet: name, v: v[i] });
    }
  });
  return { ok: true, rows: rows, sheets: sheets, log: readLog_(), ssName: ss.getName(), ssId: ss.getId() };
}

function readLog_() {
  const sh = ss_().getSheetByName(LOG_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const first = Math.max(2, sh.getLastRow() - 3000 + 1);
  const v = sh.getRange(first, 1, sh.getLastRow() - first + 1, LOG_HEADERS.length).getValues();
  return v.filter(r => r[2]).map(r => ({
    ts: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
    player: String(r[1]), key: String(r[2]), result: String(r[8]),
    amount: Number(r[9]) || 0,
    appt: r[10] instanceof Date ? Utilities.formatDate(r[10], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[10] || ''),
    note: String(r[11] || ''), exp: Number(r[12]) || 0, id: String(r[13] || ''),
  }));
}

/** บันทึกผลการลงพื้นที่ 1 รายการ */
function apiSubmit(p) {
  p = p || {};
  try { use_(p); } catch (err) { return { ok: false, error: err.message }; }
  const r = RESULTS[p.result];
  if (!r) return { ok: false, error: 'ผลการลงพื้นที่ไม่ถูกต้อง' };
  const player = String(p.player || '').trim().slice(0, 30);
  if (!player) return { ok: false, error: 'ไม่มีชื่อพัฒนากร' };
  if (!p.key) return { ok: false, error: 'ไม่มีรหัสสัญญา' };
  const amount = p.result === 'paid' ? Math.max(0, Math.round(Number(p.amount) || 0)) : 0;
  if (p.result === 'paid' && amount <= 0) return { ok: false, error: 'ต้องใส่จำนวนเงิน' };
  const appt = p.result === 'appt' ? String(p.appt || '').slice(0, 10) : '';
  const note = String(p.note || '').slice(0, 300);
  const now = new Date();

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    logSheet_().appendRow([
      now, safe_(player), safe_(p.key), safe_(p.sheet), safe_(p.contract), safe_(p.project), safe_(p.tambon),
      r.label, p.result, amount, appt, safe_(note), r.exp, safe_(String(p.id || '').slice(0, 40)),
    ]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, entry: { ts: now.toISOString(), player, key: String(p.key), result: p.result, amount, appt, note, exp: r.exp, id: String(p.id || '') } };
}

// ===================== จัดการข้อมูลกลุ่ม (เพิ่ม / แก้ไข / ลบ) =====================
function dataSheet_(name) {
  if (!DATA_SHEET_RE.test(String(name || ''))) throw new Error('ชื่อแท็บไม่ถูกต้อง: ' + name);
  const sh = ss_().getSheetByName(String(name));
  if (!sh) throw new Error('ไม่พบแท็บ ' + name);
  return sh;
}

function findContractRow_(sh, contract) {
  const n = sh.getLastRow();
  if (n < 2) return -1;
  const v = sh.getRange(2, 4, n - 1, 1).getDisplayValues();
  const want = String(contract).trim();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim() === want) return i + 2;
  return -1;
}

function yearOfSheet_(name) {
  const m = String(name).match(/(\d{2,4})/);
  return m ? (m[1].length === 2 ? '25' + m[1] : m[1]) : '';
}

function contractValues_(p) {
  const t = (v, n) => safe_(String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n));
  const contract = t(p.contract, 40), project = t(p.project, 150);
  if (!contract) throw new Error('ต้องใส่เลขที่สัญญา');
  if (!project) throw new Error('ต้องใส่ชื่อโครงการ');
  const loan = Number(String(p.loan == null ? '' : p.loan).replace(/,/g, ''));
  if (!isFinite(loan) || loan < 0) throw new Error('จำนวนเงินกู้ไม่ถูกต้อง');
  return [t(p.prov, 60), t(p.amp, 60), yearOfSheet_(p.sheet), contract, project, t(p.proposer, 100),
    t(p.addr, 250), loan, t(p.pay, 80), t(p.proj, 60)];
}

function writeContractRow_(sh, row, vals) {
  sh.getRange(row, 4).setNumberFormat('@');          // เลขที่สัญญา เก็บเป็นข้อความ ไม่ให้เลขศูนย์หน้าหาย
  sh.getRange(row, 8).setNumberFormat('#,##0.00');   // จำนวนเงินกู้
  sh.getRange(row, 1, 1, 10).setValues([vals]);
}

function moveToTrash_(kind, fromSheet, values, who) {
  trashSheet_().appendRow([new Date(), safe_(who), kind, fromSheet].concat(values.map(v => safe_(v))));
}

/** เพิ่มกลุ่มใหม่ (ไม่มี p.orig) หรือแก้ไขกลุ่มเดิม (มี p.orig = เลขที่สัญญาเดิม, p.origSheet = แท็บเดิม) */
function apiSaveContract(p) {
  p = p || {};
  try { use_(p); } catch (err) { return { ok: false, error: err.message }; }
  const who = String(p.player || '').trim().slice(0, 30) || 'ไม่ระบุ';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = dataSheet_(p.sheet);
    const vals = contractValues_(p);
    const dup = findContractRow_(sh, vals[3]);
    if (p.orig) {
      const fromName = p.origSheet || p.sheet;
      const from = dataSheet_(fromName);
      const row = findContractRow_(from, p.orig);
      if (row < 0) return { ok: false, error: 'ไม่พบสัญญาเดิมในแท็บ ' + fromName + ' (อาจถูกแก้ในชีตไปแล้ว ลองดึงข้อมูลใหม่)' };
      if (fromName === String(p.sheet)) {
        if (dup > 0 && dup !== row) return { ok: false, error: 'เลขที่สัญญานี้มีอยู่แล้วในแท็บ ' + p.sheet };
        writeContractRow_(sh, row, vals);
      } else { // ย้ายไปแท็บปีอื่น
        if (dup > 0) return { ok: false, error: 'เลขที่สัญญานี้มีอยู่แล้วในแท็บ ' + p.sheet };
        writeContractRow_(sh, Math.max(sh.getLastRow(), 1) + 1, vals);
        from.deleteRow(row);
      }
    } else {
      if (dup > 0) return { ok: false, error: 'เลขที่สัญญานี้มีอยู่แล้วในแท็บ ' + p.sheet };
      writeContractRow_(sh, Math.max(sh.getLastRow(), 1) + 1, vals);
    }
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/** ลบกลุ่ม: ย้ายทั้งแถวไปแท็บ "ถังขยะ" แล้วลบออกจากแท็บปี */
function apiDeleteContract(p) {
  p = p || {};
  try { use_(p); } catch (err) { return { ok: false, error: err.message }; }
  const who = String(p.player || '').trim().slice(0, 30) || 'ไม่ระบุ';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = dataSheet_(p.sheet);
    const row = findContractRow_(sh, p.contract);
    if (row < 0) return { ok: false, error: 'ไม่พบสัญญานี้ในแท็บ ' + p.sheet };
    const vals = sh.getRange(row, 1, 1, Math.max(10, sh.getLastColumn())).getDisplayValues()[0];
    moveToTrash_('กลุ่ม/สัญญา', p.sheet, vals, who);
    sh.deleteRow(row);
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/** ลบบันทึกการลงพื้นที่ 1 รายการ (หาจากรหัสบันทึก หรือเวลา+สัญญา+ผู้บันทึก) ย้ายไปถังขยะ */
function apiDeleteLog(p) {
  p = p || {};
  try { use_(p); } catch (err) { return { ok: false, error: err.message }; }
  const who = String(p.player || '').trim().slice(0, 30) || 'ไม่ระบุ';
  const sh = ss_().getSheetByName(LOG_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: false, error: 'ไม่มีบันทึกในชีต' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const n = sh.getLastRow() - 1;
    const v = sh.getRange(2, 1, n, LOG_HEADERS.length).getValues();
    let row = -1, best = 1e15;
    const t = p.ts ? new Date(p.ts).getTime() : NaN;
    for (let i = 0; i < v.length; i++) {
      const r = v[i];
      if (p.id && String(r[13]) === String(p.id)) { row = i + 2; break; }
      if (String(r[2]) === String(p.key) && String(r[1]) === String(p.player) && String(r[8]) === String(p.result) && r[0] instanceof Date && !isNaN(t)) {
        const d = Math.abs(r[0].getTime() - t);
        if (d < 10 * 60 * 1000 && d < best) { best = d; row = i + 2; }
      }
    }
    if (row < 0) return { ok: false, error: 'ไม่พบบันทึกนี้ในชีต (อาจถูกลบไปแล้ว)' };
    const vals = sh.getRange(row, 1, 1, LOG_HEADERS.length).getDisplayValues()[0];
    moveToTrash_('บันทึกติดตาม', LOG_SHEET, vals, who);
    sh.deleteRow(row);
  } catch (err) {
    return { ok: false, error: String(err && err.message || err) };
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/** กันสูตรแปลกปลอม (formula injection) เวลาเขียนข้อความลงชีต */
function safe_(v) {
  const s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
