/**
 * TIMEPULSE PIXEL HR - Google Apps Script Backend API
 * รองรับการเชื่อมต่อจาก GitHub Pages ผ่าน fetch() (GET / POST JSON)
 */

const SHEET_NAMES = {
  EMPLOYEES: 'Employees',
  LOGS: 'Logs',
  FEED: 'Feed'
};

// รับคำขอ GET จาก GitHub Pages (?action=getState)
function doGet(e) {
  initSheetsIfNeeded();
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : '';

  if (action === 'getState') {
    const state = getAppState();
    return ContentService.createTextOutput(JSON.stringify(state))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return ContentService.createTextOutput(JSON.stringify({ ok: true, message: 'TIMEPULSE API Ready' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// รับคำขอ POST จาก GitHub Pages (saveState)
function doPost(e) {
  initSheetsIfNeeded();
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    if (body.action === 'saveState' && body.state) {
      saveAppState(body.state);
      return ContentService.createTextOutput(JSON.stringify({ ok: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Invalid action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ตรวจสอบและสร้าง Sheet พร้อมข้อมูลพนักงาน 15 คนครั้งแรก
function initSheetsIfNeeded() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Sheet: Employees
  let empSheet = ss.getSheetByName(SHEET_NAMES.EMPLOYEES);
  if (!empSheet) {
    empSheet = ss.insertSheet(SHEET_NAMES.EMPLOYEES);
    empSheet.appendRow(['id', 'name', 'dept', 'role', 'shiftStart', 'shiftEnd', 'shirt', 'hair', 'skin', 'acc', 'streak', 'onTimePct', 'onBreak']);
    const seedEmps = [
      ['EMP-001', 'ธนากร วัฒนากูล', 'IT', 'Senior System Engineer', '09:00', '18:00', '#1e40af', '#1e293b', '#f6cba7', 'glasses', 16, 96, false],
      ['EMP-002', 'พิมพ์ชนก อรุณรัตน์', 'บัญชี', 'Senior Accountant', '08:30', '17:30', '#0284c7', '#4a2c2a', '#fde0c4', 'glasses', 22, 99, false],
      ['EMP-003', 'ณัฐพล ศรีสุวรรณ', 'การตลาด', 'Digital Marketing Lead', '09:00', '18:00', '#6366f1', '#27272a', '#e8b896', 'headphones', 7, 88, false],
      ['EMP-004', 'กัญญารัตน์ ใจดี', 'ขาย', 'Account Executive', '08:30', '17:30', '#10b981', '#3b2416', '#fcd5b5', 'tie', 19, 98, false],
      ['EMP-005', 'ภาณุพงศ์ เกียรติชัย', 'IT', 'Full-Stack Developer', '09:00', '18:00', '#2563eb', '#18181b', '#ecc29f', 'headphones', 4, 84, false],
      ['EMP-006', 'ศิริพร มณีวงศ์', 'บัญชี', 'Finance Officer', '08:30', '17:30', '#0d9488', '#5c3317', '#fde0c4', 'none', 12, 95, false],
      ['EMP-007', 'วรเมธ สุขเจริญ', 'การตลาด', 'Content & Brand Specialist', '09:00', '18:00', '#3b82f6', '#262626', '#e5b591', 'none', 9, 92, false],
      ['EMP-008', 'ชลธิชา ปัญญาเลิศ', 'ขาย', 'Sales Coordinator', '10:00', '19:00', '#059669', '#3f1d38', '#fcd5b5', 'tie', 11, 94, false],
      ['EMP-009', 'ภัทรพล รัตนโชติ', 'IT', 'Network Administrator', '09:00', '18:00', '#1e3a8a', '#1e293b', '#f6cba7', 'glasses', 14, 97, false],
      ['EMP-010', 'สุนิสา คำแหง', 'บัญชี', 'Payroll Specialist', '08:30', '17:30', '#0284c7', '#3b2416', '#fde0c4', 'none', 18, 98, false],
      ['EMP-011', 'ธีรภัทร จันทร์เพ็ญ', 'การตลาด', 'Graphic Designer', '10:00', '19:00', '#6366f1', '#18181b', '#e8b896', 'headphones', 5, 86, false],
      ['EMP-012', 'อารียา วงศ์สุวรรณ', 'ขาย', 'Key Account Manager', '08:30', '17:30', '#10b981', '#4a2c2a', '#fcd5b5', 'tie', 20, 99, false],
      ['EMP-013', 'กิตติศักดิ์ พงษ์ไพศาล', 'IT', 'QA & Tester Engineer', '09:00', '18:00', '#2563eb', '#27272a', '#ecc29f', 'glasses', 10, 93, false],
      ['EMP-014', 'นฤมล สายชล', 'บัญชี', 'Tax & Audit Officer', '08:30', '17:30', '#0d9488', '#5c3317', '#fde0c4', 'glasses', 15, 96, false],
      ['EMP-015', 'ปฏิภาณ เมธากุล', 'ขาย', 'Business Development', '09:00', '18:00', '#059669', '#1e293b', '#e5b591', 'none', 8, 91, false]
    ];
    empSheet.getRange(2, 1, seedEmps.length, seedEmps[0].length).setValues(seedEmps);
  }

  // 2. Sheet: Logs
  let logSheet = ss.getSheetByName(SHEET_NAMES.LOGS);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_NAMES.LOGS);
    logSheet.appendRow(['id', 'slipNo', 'empId', 'date', 'checkIn', 'checkOut', 'mode', 'status', 'note']);
  }

  // 3. Sheet: Feed
  let feedSheet = ss.getSheetByName(SHEET_NAMES.FEED);
  if (!feedSheet) {
    feedSheet = ss.insertSheet(SHEET_NAMES.FEED);
    feedSheet.appendRow(['time', 'text', 'type']);
  }
}

// ดึงข้อมูลทั้งหมดส่งไปให้หน้าเว็บ
function getAppState() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const readSheet = (name) => {
    const sheet = ss.getSheetByName(name);
    if (!sheet) return [];
    const data = sheet.getDataRange().getDisplayValues();
    if (data.length <= 1) return [];
    const headers = data[0];
    return data.slice(1).map(row => {
      const obj = {};
      headers.forEach((h, i) => {
        let val = row[i];
        if (h === 'streak' || h === 'onTimePct') val = Number(val) || 0;
        if (h === 'onBreak') val = (val === 'TRUE' || val === 'true' || val === true);
        obj[h] = val;
      });
      return obj;
    });
  };

  return {
    employees: readSheet(SHEET_NAMES.EMPLOYEES),
    logs: readSheet(SHEET_NAMES.LOGS).reverse(),
    feed: readSheet(SHEET_NAMES.FEED).reverse()
  };
}

// บันทึกข้อมูลทั้งหมดจากหน้าเว็บกลับลง Google Sheets
function saveAppState(stateObj) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const writeSheet = (name, headers, rows) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    sheet.clearContents();
    sheet.appendRow(headers);
    if (rows && rows.length > 0) {
      const values = rows.map(obj => headers.map(h => obj[h] !== undefined ? obj[h] : ''));
      sheet.getRange(2, 1, values.length, headers.length).setValues(values);
    }
  };

  writeSheet(
    SHEET_NAMES.EMPLOYEES,
    ['id', 'name', 'dept', 'role', 'shiftStart', 'shiftEnd', 'shirt', 'hair', 'skin', 'acc', 'streak', 'onTimePct', 'onBreak'],
    stateObj.employees || []
  );

  writeSheet(
    SHEET_NAMES.LOGS,
    ['id', 'slipNo', 'empId', 'date', 'checkIn', 'checkOut', 'mode', 'status', 'note'],
    [...(stateObj.logs || [])].reverse()
  );

  writeSheet(
    SHEET_NAMES.FEED,
    ['time', 'text', 'type'],
    [...(stateObj.feed || [])].slice(0, 50).reverse()
  );

  return { success: true };
}
