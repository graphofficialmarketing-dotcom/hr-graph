/**
 * ฟอร์มลงทะเบียนประวัติพนักงาน -> บันทึกลง Google Sheet "ทะเบียนประวัติพนักงาน"
 * วิธีใช้: ดูขั้นตอนใน README หรือในแชต
 */

const SPREADSHEET_ID = '1DqB7UOnJZcNk6HlMCR4ayowzrOPVgn624ShMriN5lEg';
const SHEET_NAME = 'ข้อมูลพนักงาน';
const COMPANY_NAME = 'บริษัทของเรา'; // เปลี่ยนเป็นชื่อบริษัทของคุณ

// ตัวเลือกในฟอร์ม แก้ไขได้ตามต้องการ
const DEPARTMENTS = ['บัญชีและการเงิน', 'ทรัพยากรบุคคล', 'การตลาด', 'ขาย', 'ไอที', 'ปฏิบัติการ', 'อื่นๆ'];
const EMPLOYMENT_TYPES = ['พนักงานประจำ', 'พนักงานสัญญาจ้าง', 'พนักงานทดลองงาน', 'พาร์ทไทม์', 'นักศึกษาฝึกงาน'];

function doGet() {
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
  const required = ['employeeId', 'prefix', 'firstName', 'lastName', 'phone', 'department', 'position', 'employmentType', 'startDate'];
  for (const key of required) {
    if (!data[key] || String(data[key]).trim() === '') {
      throw new Error('กรุณากรอกข้อมูลที่มีเครื่องหมาย * ให้ครบ');
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    const lastRow = sheet.getLastRow();
    const id = String(data.employeeId).trim();

    // กันรหัสพนักงานซ้ำ
    if (lastRow > 1) {
      const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues().flat().map(String);
      if (ids.includes(id)) {
        throw new Error('รหัสพนักงาน ' + id + ' ลงทะเบียนไว้แล้ว หากต้องการแก้ไขข้อมูล กรุณาติดต่อฝ่ายบุคคล');
      }
    }

    const timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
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
      (data.emergencyName || '').trim(),
      (data.emergencyPhone || '').trim()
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
