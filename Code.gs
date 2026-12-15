/**
 * ฟอร์มลงทะเบียนพนักงานใหม่ -> ผู้อนุมัติตรวจ -> บันทึกลง Google Sheet "ทะเบียนประวัติพนักงาน"
 *
 * ติดตั้ง: 1) วางโค้ดนี้แทนของเดิม  2) เลือกฟังก์ชัน setup แล้วกด Run
 *          3) กรอกชื่อและอีเมลผู้อนุมัติในแท็บ "ผู้อนุมัติ" แถวที่ 2
 *          4) Deploy > Manage deployments > รูปดินสอ > Version: New version > Deploy
 * ส่งอีเมลให้ผู้อนุมัติซ้ำ: เลือกฟังก์ชัน resendPending แล้วกด Run
 */

const SPREADSHEET_ID = '1DqB7UOnJZcNk6HlMCR4ayowzrOPVgn624ShMriN5lEg';
const SHEET_NAME = 'ข้อมูลพนักงาน';
const BOOKBANK_FOLDER_ID = '1UhLlW9eyM-AbdOuuQpsM0uAtF1CxFieW'; // โฟลเดอร์ "Book Bank พนักงาน" ใน Drive
const COMPANY_NAME = 'GRAPH';

const PENDING_SHEET = 'รออนุมัติ';
const APPROVER_SHEET = 'ผู้อนุมัติ';
// ที่อยู่เว็บ ถ้าเปลี่ยนโดเมนให้แก้บรรทัดนี้บรรทัดเดียว แล้ว Deploy เป็น New version
const SITE_URL = 'https://hr.graphcoffeeco.com';
const APPROVE_URL = SITE_URL + '/approve.html';
// คอลัมน์ในแท็บ "รออนุมัติ": 8 ช่องแรกเป็นสถานะ ตามด้วย 24 ช่องเหมือนแท็บ "ข้อมูลพนักงาน"
const META = ['เลขคำขอ', 'สถานะ', 'ผู้อนุมัติ', 'อีเมลผู้อนุมัติ', 'การส่งอีเมล', 'วันเวลาที่ตัดสิน', 'เหตุผล', 'รหัสลิงก์ (ห้ามแก้)'];
const WAIT = 'รออนุมัติ', OK = 'อนุมัติแล้ว', NO = 'ไม่อนุมัติ';
const COLS = 24, FILE_COL = 23;

// ตัวเลือกในหน้าอนุมัติ เพิ่มหรือแก้ได้ตามต้องการ แล้ว Deploy เป็น New version (ไม่ต้องแก้ไฟล์ใน GitHub)
const DEPARTMENTS = ['Accounting', 'Bakery', 'Barista', 'Cook', 'General', 'HR', 'Marketing', 'Office', 'R&D', 'Roastery', 'Support Bakery', 'Support Barista', 'Support Cook'];
const POSITIONS = [
  'Management', 'General Manager', 'Asst. Manager', 'Coffee and Retail Manager', 'Coffee and Retail Asst. Manager', 'Assistant HR Manager', 'Admin and Marketing Asst. Manager',
  'Supervisor', 'Supervisor General', 'Coffee and Retail Supervisor', 'Cook Supervisor', 'Assistant Bakery Supervisor',
  'Barista', 'Junior Barista', 'Support Barista', 'Bakery', 'Cook', 'General Roastery', 'R&D', 'Product & Development',
  'Creative', 'Accounting Staff', 'Admin', 'Purchasing Department', 'General Staff', 'Part-time', 'Part-time (Full)'
];
const EMPLOYMENT_TYPES = ['พนักงานประจำ', 'พนักงานสัญญาจ้าง', 'พนักงานทดลองงาน', 'พาร์ทไทม์', 'นักศึกษาฝึกงาน'];

// รับข้อมูลจากฟอร์มบนเว็บไซต์ (เช่น hr-graph.vercel.app)
function doPost(e) {
  let result;
  try {
    const data = JSON.parse(e.postData.contents);
    if (data.action === 'view') result = { ok: true, request: viewRequest(data.token) };
    else if (data.action === 'decide') result = { ok: true, message: decideRequest(data) };
    else result = { ok: true, message: submitForm(data) };
  } catch (err) {
    result = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput('ระบบรับข้อมูลพนักงาน GRAPH ทำงานปกติ กรอกฟอร์มได้ที่ ' + SITE_URL);
}

function submitForm(data) {
  const required = ['employeeId', 'prefix', 'firstName', 'lastName', 'phone', 'startDate', 'bankName', 'bankAccount', 'bankAccountName'];
  for (const key of required) {
    if (!data[key] || String(data[key]).trim() === '') {
      throw new Error('กรุณากรอกข้อมูลที่มีเครื่องหมาย * ให้ครบ');
    }
  }
  data.bankAccount = String(data.bankAccount).replace(/[-\s]/g, '');
  if (!/^[0-9]{10,15}$/.test(String(data.bankAccount))) {
    throw new Error('เลขที่บัญชีต้องเป็นตัวเลข 10-15 หลัก');
  }
  const file = data.bookbankFile;
  if (!file || !file.data) {
    throw new Error('กรุณาแนบรูปหน้าบุ๊คแบงก์');
  }
  if (!/^(image\/|application\/pdf)/.test(file.type)) {
    throw new Error('ไฟล์บุ๊คแบงก์ต้องเป็นรูปภาพหรือ PDF');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const book = SpreadsheetApp.openById(SPREADSHEET_ID);
    const pending = pendingSheet_(book);
    const id = String(data.employeeId).trim();
    const manager = approver_(book);

    // กันรหัสพนักงานซ้ำ (คอลัมน์ B = รหัสพนักงาน)
    if (isRegistered_(book, id)) {
      throw new Error('รหัสพนักงาน ' + id + ' ลงทะเบียนไว้แล้ว หากต้องการแก้ไขข้อมูล กรุณาติดต่อฝ่ายบุคคล');
    }
    if (readPending_(pending).some(r => r.status === WAIT && r.data[1] === id)) {
      throw new Error('รหัสพนักงาน ' + id + ' ส่งข้อมูลแล้วและกำลังรออนุมัติ');
    }

    const timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    // เก็บไฟล์บุ๊คแบงก์ในโฟลเดอร์ Drive (เฉพาะเจ้าของ Drive เปิดดูได้)
    const ext = (file.name.match(/\.[a-zA-Z0-9]+$/) || [file.type === 'application/pdf' ? '.pdf' : '.jpg'])[0];
    const fileName = id + '_' + String(data.firstName).trim() + '_' + String(data.lastName).trim() + '_bookbank' + ext;
    const blob = Utilities.newBlob(Utilities.base64Decode(file.data), file.type, fileName);
    const saved = DriveApp.getFolderById(BOOKBANK_FOLDER_ID).createFile(blob.setName(WAIT + '_' + fileName));
    const row = [
      timestamp,
      id,
      data.prefix,
      String(data.firstName).trim(),
      String(data.lastName).trim(),
      (data.nickname || '').trim(),
      data.birthDate || '',
      String(data.phone).trim(),
      (data.email || '').trim(),
      '', // แผนก: ผู้อนุมัติกรอก
      '', // ตำแหน่ง: ผู้อนุมัติกรอก
      data.employmentType || '', // ประเภทการจ้าง: ผู้อนุมัติเลือก
      data.startDate,
      (data.address || '').trim(),
      data.subdistrict || '',
      data.district || '',
      data.province || '',
      (data.postcode || '').trim(),
      (data.emergencyName || '').trim(),
      (data.emergencyPhone || '').trim(),
      data.bankName,
      String(data.bankAccount).trim(),
      String(data.bankAccountName).trim(),
      saved.getUrl()
    ];

    const token = newToken_();
    const meta = ['R' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyMMddHHmmss') + '-' + id, WAIT, manager.name, manager.email, '', '', '', hash_(token)];
    const at = appendText_(pending, meta.concat(row));
    pending.getRange(at, 5).setValue(notify_(manager, row, token));
    return 'ส่งข้อมูลเรียบร้อยแล้ว รออนุมัติ';
  } finally {
    lock.releaseLock();
  }
}

// ---------- การอนุมัติ ----------

// เปิดดูคำขอจากลิงก์ในอีเมล (ใช้ได้จนกว่าจะตัดสิน)
function viewRequest(token) {
  const r = findByToken_(pendingSheet_(SpreadsheetApp.openById(SPREADSHEET_ID)), token);
  if (r.status !== WAIT) return { status: r.status, decidedAt: r.decidedAt };
  const heads = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME).getRange(1, 1, 1, COLS).getDisplayValues()[0];
  let file = null;
  try {
    const b = DriveApp.getFileById(fileId_(r.data[FILE_COL])).getBlob();
    file = { type: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
  } catch (err) { /* หน้าอนุมัติจะแจ้งว่าเปิดไฟล์ไม่ได้ */ }
  return { status: WAIT, approver: r.approver, departments: DEPARTMENTS, positions: POSITIONS, types: EMPLOYMENT_TYPES, fields: heads.slice(0, FILE_COL).map((h, i) => [h, r.data[i]]), file: file };
}

function decideRequest(d) {
  const approve = d.decision === 'approve';
  const reason = String(d.reason || '').trim().slice(0, 500);
  if (!approve && d.decision !== 'reject') throw new Error('คำสั่งไม่ถูกต้อง');
  if (!approve && !reason) throw new Error('กรุณาใส่เหตุผลที่ไม่อนุมัติ');
  if (approve && DEPARTMENTS.indexOf(d.department) < 0) throw new Error('กรุณาเลือกแผนก');
  if (approve && POSITIONS.indexOf(d.position) < 0) throw new Error('กรุณาเลือกตำแหน่ง');
  if (approve && EMPLOYMENT_TYPES.indexOf(d.employmentType) < 0) throw new Error('กรุณาเลือกประเภทการจ้าง');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const book = SpreadsheetApp.openById(SPREADSHEET_ID);
    const pending = pendingSheet_(book);
    const r = findByToken_(pending, d.token);
    if (r.status !== WAIT) throw new Error('คำขอนี้ดำเนินการไปแล้ว (' + r.status + ')');
    const id = r.data[1];
    if (approve) {
      if (isRegistered_(book, id)) throw new Error('รหัสพนักงาน ' + id + ' มีในทะเบียนแล้ว กรุณาแจ้งฝ่ายบุคคล');
      r.data[9] = d.department;
      r.data[10] = d.position;
      r.data[11] = d.employmentType;
      appendText_(book.getSheetByName(SHEET_NAME), r.data);
      pending.getRange(r.row, META.length + 10, 1, 3).setNumberFormat('@').setValues([[d.department, d.position, d.employmentType]]);
    }
    const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    pending.getRange(r.row, 2).setValue(approve ? OK : NO);
    pending.getRange(r.row, 6, 1, 2).setNumberFormat('@').setValues([[now, safe_(reason)]]);
    try {
      const f = DriveApp.getFileById(fileId_(r.data[FILE_COL]));
      f.setName(f.getName().replace(WAIT + '_', approve ? '' : NO + '_'));
    } catch (err) { console.error(err); }
    try { tellEmployee_(r.data, approve, reason); } catch (err) { console.error(err); }
    return approve ? 'อนุมัติแล้ว ข้อมูลเข้าทะเบียนพนักงานเรียบร้อย' : 'บันทึกว่าไม่อนุมัติแล้ว';
  } finally {
    lock.releaseLock();
  }
}

// รันครั้งแรกครั้งเดียว: สร้างแท็บและขอสิทธิ์ส่งอีเมล
function setup() {
  const book = SpreadsheetApp.openById(SPREADSHEET_ID);
  pendingSheet_(book);
  if (!book.getSheetByName(APPROVER_SHEET)) {
    const s = book.insertSheet(APPROVER_SHEET);
    s.getRange(1, 1, 1, 2).setValues([['ชื่อผู้อนุมัติ', 'อีเมล']]);
    s.setFrozenRows(1);
    s.setColumnWidths(1, 2, 260);
  }
  DriveApp.getFolderById(BOOKBANK_FOLDER_ID).getName();
  console.log('พร้อมใช้งาน ส่งอีเมลได้อีกวันนี้ ' + MailApp.getRemainingDailyQuota() + ' ฉบับ');
}

// ส่งอีเมลซ้ำให้ทุกคำขอที่ยังรออยู่ (ลิงก์เดิมจะใช้ไม่ได้)
// ถ้าเปลี่ยนผู้อนุมัติ ให้แก้ในแท็บ "ผู้อนุมัติ" ก่อนแล้วค่อยรัน
function resendPending() {
  const book = SpreadsheetApp.openById(SPREADSHEET_ID);
  const pending = pendingSheet_(book);
  const m = approver_(book);
  const list = readPending_(pending).filter(r => r.status === WAIT);
  list.forEach(r => {
    const token = newToken_();
    pending.getRange(r.row, 3, 1, 2).setValues([[safe_(m.name), safe_(m.email)]]);
    pending.getRange(r.row, 8).setValue(hash_(token));
    pending.getRange(r.row, 5).setValue(notify_(m, r.data, token));
  });
  console.log('ส่งซ้ำ ' + list.length + ' คำขอ');
}

function pendingSheet_(book) {
  let s = book.getSheetByName(PENDING_SHEET);
  if (!s) {
    const heads = book.getSheetByName(SHEET_NAME).getRange(1, 1, 1, COLS).getDisplayValues()[0];
    s = book.insertSheet(PENDING_SHEET);
    s.getRange(1, 1, 1, META.length + COLS).setValues([META.concat(heads)]);
    s.setFrozenRows(1);
    s.hideColumns(8);
  }
  return s;
}
function readPending_(s) {
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, META.length + COLS).getDisplayValues()
    .map((v, i) => ({ row: i + 2, status: v[1], approver: v[2], decidedAt: v[5], hash: v[7], data: v.slice(META.length) }));
}
function findByToken_(s, token) {
  const h = /^[0-9a-f]{64}$/.test(String(token)) ? hash_(token) : null;
  const r = h && readPending_(s).find(x => x.hash === h);
  if (!r) throw new Error('ลิงก์ไม่ถูกต้องหรือถูกแทนที่แล้ว กรุณาใช้ลิงก์ในอีเมลฉบับล่าสุด');
  return r;
}
function isRegistered_(book, id) {
  const s = book.getSheetByName(SHEET_NAME), n = s.getLastRow();
  return n > 1 && s.getRange(2, 2, n - 1, 1).getDisplayValues().some(v => v[0].trim() === id);
}
// ผู้อนุมัติคนเดียว อ่านจากแถวที่ 2 ของแท็บ "ผู้อนุมัติ"
function approver_(book) {
  const s = book.getSheetByName(APPROVER_SHEET);
  const v = s && s.getLastRow() > 1 ? s.getRange(2, 1, 1, 2).getDisplayValues()[0] : ['', ''];
  const email = v[1].trim();
  return /^[^\s@,;]+@[^\s@,;]+$/.test(email) ? { name: v[0].trim() || 'ผู้อนุมัติ', email: email } : { name: '', email: '' };
}
function notify_(m, d, token) {
  if (!m.email) return 'ยังไม่มีอีเมลผู้อนุมัติ';
  const name = d[2] + d[3] + ' ' + d[4], url = APPROVE_URL + '#' + token;
  try {
    MailApp.sendEmail({
      to: m.email, name: COMPANY_NAME + ' HR',
      subject: 'รออนุมัติ: พนักงานใหม่ ' + name.replace(/[\r\n]/g, ' '),
      body: 'เรียน คุณ' + m.name + '\n\n' + name + ' (รหัส ' + d[1] + ') ส่งข้อมูลลงทะเบียนพนักงานใหม่แล้ว ข้อมูลจะเข้าทะเบียนเมื่อคุณเลือกแผนก ตำแหน่ง ประเภทการจ้าง และกดอนุมัติ\n\nตรวจและอนุมัติที่นี่:\n' + url + '\n\nลิงก์นี้เปิดดูข้อมูลส่วนตัวของพนักงานได้ กรุณาอย่าส่งต่อ',
      htmlBody: '<div style="font-family:sans-serif;font-size:16px;line-height:1.6;color:#111;max-width:520px"><p>เรียน คุณ' + esc_(m.name) + '</p><p><b>' + esc_(name) + '</b> (รหัส ' + esc_(d[1]) + ') ส่งข้อมูลลงทะเบียนพนักงานใหม่แล้ว ข้อมูลจะเข้าทะเบียนเมื่อคุณเลือกแผนก ตำแหน่ง ประเภทการจ้าง และกดอนุมัติ</p><p>วันที่เริ่มงาน: ' + esc_(d[12]) + '</p><p><a href="' + url + '" style="display:inline-block;background:#111;color:#fff;padding:12px 24px;text-decoration:none">ตรวจและอนุมัติ</a></p><p style="font-size:13px;color:#666">ลิงก์นี้เปิดดูข้อมูลส่วนตัวของพนักงานได้ กรุณาอย่าส่งต่อ</p></div>'
    });
    return 'ส่งแล้ว';
  } catch (err) { console.error(err); return 'ส่งไม่สำเร็จ'; }
}
function tellEmployee_(d, approve, reason) {
  if (!/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(d[8])) return;
  MailApp.sendEmail({
    to: d[8], name: COMPANY_NAME + ' HR',
    subject: approve ? 'ข้อมูลพนักงานของคุณได้รับการอนุมัติแล้ว' : 'ข้อมูลพนักงานของคุณต้องแก้ไขและส่งใหม่',
    body: 'เรียน คุณ' + d[3] + '\n\n' + (approve ? 'บริษัทอนุมัติข้อมูลของคุณแล้ว และข้อมูลเข้าทะเบียนพนักงานเรียบร้อย' : 'ข้อมูลของคุณยังไม่ได้รับการอนุมัติ\nเหตุผล: ' + reason + '\n\nกรุณาแก้ไขแล้วส่งใหม่ที่ ' + SITE_URL) + '\n\nฝ่ายบุคคล ' + COMPANY_NAME
  });
}
// เขียนเป็นข้อความเสมอ เพื่อไม่ให้เลข 0 นำหน้าหาย และไม่ให้ข้อความที่ขึ้นต้นด้วย = กลายเป็นสูตร
function appendText_(s, values) {
  const at = s.getLastRow() + 1;
  if (at > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 20);
  s.getRange(at, 1, 1, values.length).setNumberFormat('@').setValues([values.map(safe_)]);
  return at;
}
function safe_(v) { const t = String(v == null ? '' : v); return /^[=+@]/.test(t) || /^-[^0-9]/.test(t) ? "'" + t : t; }
function esc_(v) { return String(v).replace(/[&<>"']/g, c => '&#' + c.charCodeAt(0) + ';'); }
function newToken_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }
function hash_(t) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t)); }
function fileId_(url) { const m = String(url).match(/[-\w]{25,}/); if (!m) throw new Error('ไม่พบไฟล์'); return m[0]; }
