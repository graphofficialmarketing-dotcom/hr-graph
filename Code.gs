/**
 * ฟอร์มลงทะเบียนประวัติพนักงาน -> บันทึกลง Google Sheet "ทะเบียนประวัติพนักงาน"
 * วิธีใช้: ดูขั้นตอนใน README หรือในแชต
 */

const SPREADSHEET_ID = '1DqB7UOnJZcNk6HlMCR4ayowzrOPVgn624ShMriN5lEg';
const SHEET_NAME = 'ข้อมูลพนักงาน';
const BOOKBANK_FOLDER_ID = '1UhLlW9eyM-AbdOuuQpsM0uAtF1CxFieW'; // โฟลเดอร์ "Book Bank พนักงาน" ใน Drive
const COMPANY_NAME = 'GRAPH';

// โลโก้ทั้ง 6 แบรนด์ฝังอยู่ในไฟล์ Index.html แล้ว ไม่ต้องอัปโหลดแยก

// ตัวเลือกในฟอร์ม แก้ไขได้ตามต้องการ
const DEPARTMENTS = ['บาริสต้า / หน้าร้าน', 'ครัว / เบเกอรี่', 'โรงคั่ว (Roastery)', 'คลังสินค้า', 'การตลาด', 'บัญชีและการเงิน', 'ทรัพยากรบุคคล', 'สำนักงาน / บริหาร', 'อื่นๆ'];
const EMPLOYMENT_TYPES = ['พนักงานประจำ', 'พนักงานสัญญาจ้าง', 'พนักงานทดลองงาน', 'พาร์ทไทม์', 'นักศึกษาฝึกงาน'];

// รับข้อมูลจากฟอร์มบนเว็บไซต์ (เช่น hr-graph.vercel.app)
function doPost(e) {
  let result;
  try {
    const data = JSON.parse(e.postData.contents);
    result = { ok: true, message: submitForm(data) };
  } catch (err) {
    result = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  try {
    HtmlService.createHtmlOutputFromFile('Index');
  } catch (err) {
    return ContentService.createTextOutput('ระบบรับข้อมูลฟอร์มพนักงาน GRAPH ทำงานปกติ');
  }
  const t = HtmlService.createTemplateFromFile('Index');
  t.companyName = COMPANY_NAME;
  t.departments = DEPARTMENTS;
  t.employmentTypes = EMPLOYMENT_TYPES;
  return t.evaluate()
    .setTitle('ลงทะเบียนประวัติพนักงาน')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function submitForm(data) {
  const required = ['employeeId', 'prefix', 'firstName', 'lastName', 'phone', 'department', 'position', 'employmentType', 'startDate', 'bankName', 'bankAccount', 'bankAccountName'];
  for (const key of required) {
    if (!data[key] || String(data[key]).trim() === '') {
      throw new Error('กรุณากรอกข้อมูลที่มีเครื่องหมาย * ให้ครบ');
    }
  }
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
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    const lastRow = sheet.getLastRow();
    const id = String(data.employeeId).trim();

    // กันรหัสพนักงานซ้ำ (คอลัมน์ B = รหัสพนักงาน)
    if (lastRow > 1) {
      const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues().flat().map(String);
      if (ids.includes(id)) {
        throw new Error('รหัสพนักงาน ' + id + ' ลงทะเบียนไว้แล้ว หากต้องการแก้ไขข้อมูล กรุณาติดต่อฝ่ายบุคคล');
      }
    }

    const timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    // เก็บไฟล์บุ๊คแบงก์ในโฟลเดอร์ Drive (เฉพาะเจ้าของ Drive เปิดดูได้)
    const ext = (file.name.match(/\.[a-zA-Z0-9]+$/) || [file.type === 'application/pdf' ? '.pdf' : '.jpg'])[0];
    const fileName = id + '_' + String(data.firstName).trim() + '_' + String(data.lastName).trim() + '_bookbank' + ext;
    const blob = Utilities.newBlob(Utilities.base64Decode(file.data), file.type, fileName);
    const saved = DriveApp.getFolderById(BOOKBANK_FOLDER_ID).createFile(blob);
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
      data.department,
      String(data.position).trim(),
      data.employmentType,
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

    // บันทึกเป็นข้อความ เพื่อไม่ให้เลข 0 นำหน้าเบอร์โทร/รหัสหายไป
    const target = sheet.getRange(lastRow + 1, 1, 1, row.length);
    target.setNumberFormat('@');
    target.setValues([row]);
    return 'บันทึกข้อมูลเรียบร้อยแล้ว ขอบคุณครับ/ค่ะ';
  } finally {
    lock.releaseLock();
  }
}
