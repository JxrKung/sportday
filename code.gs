/**
 * ระบบเช็คชื่อกิจกรรมกีฬาสี (Sports Day Attendance System)
 * Backend: Google Apps Script + Google Sheets
 * ผู้จัดทำ: นายภูดิท ธัญญาสุวัฒนะ | Com&IT NEWs
 */

const SHEET_ID = '1H6S90zHnuCMev7anU38ReOcAWnnyfpkFOwegFa1qIZY';
const SHEET_NAME = 'SportsDayAttendance';

// บัญชีผู้ดูแลระบบ (รองรับทั้ง 2 ชุดตามที่กำหนด)
const ADMIN_ACCOUNTS = {
  'JxrKung': 'Frongmheeforever',
  'admin': '1234'
};

/**
 * แสดงหน้าเว็บเมื่อเข้าผ่านลิงก์ Web App หรือรองรับ GET API
 */
function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action) {
      const action = e.parameter.action;
      if (action === 'ping') {
        return createJsonOutput(pingConnection());
      }
      if (action === 'getData') {
        return createJsonOutput(getAllData());
      }
    }
  } catch (err) {
    return createJsonOutput({ success: false, message: err.message });
  }

  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('ระบบเช็คชื่อกิจกรรมกีฬาสี | Com&IT NEWs')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * รองรับการส่งข้อมูลผ่าน POST API (กรณีเรียกจากภายนอก)
 */
function doPost(e) {
  try {
    const rawData = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const payload = JSON.parse(rawData);
    const action = payload.action;

    if (action === 'register') {
      return createJsonOutput(registerStudent(payload.data));
    }
    if (action === 'updateStatus') {
      return createJsonOutput(updateAttendanceStatus(payload.id, payload.status));
    }
    if (action === 'delete') {
      return createJsonOutput(deleteStudentRecord(payload.id));
    }
    if (action === 'login') {
      return createJsonOutput(verifyAdminLogin(payload.username, payload.password));
    }
    if (action === 'getData') {
      return createJsonOutput(getAllData());
    }
    if (action === 'ping') {
      return createJsonOutput(pingConnection());
    }

    return createJsonOutput({ success: false, message: 'ไม่พบคำสั่งที่ระบุ' });
  } catch (error) {
    return createJsonOutput({ success: false, message: 'เกิดข้อผิดพลาด: ' + error.message });
  }
}

/**
 * สร้าง JSON Response
 */
function createJsonOutput(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * เชื่อมต่อและเตรียม Sheet อัตโนมัติหากยังไม่มีหัวตาราง
 */
function getOrCreateSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    const headers = [
      'ID',
      'รหัสนักศึกษา',
      'คำนำหน้าชื่อ',
      'ชื่อ',
      'นามสกุล',
      'ระดับชั้น',
      'สาขาวิชา',
      'ชั้นปี',
      'ห้อง',
      'สี',
      'สถานะ',
      'วันเวลาลงทะเบียน',
      'วันเวลาเช็คชื่อล่าสุด'
    ];
    sheet.appendRow(headers);

    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#0f172a');
    headerRange.setFontColor('#ffffff');
    headerRange.setHorizontalAlignment('center');

    // ตั้งค่าคอลัมน์รหัสนักศึกษาเป็นข้อความ เพื่อป้องกันเลข 0 ด้านหน้าหาย
    sheet.getRange('B:B').setNumberFormat('@');
    sheet.setFrozenRows(1);
  }

  return sheet;
}

/**
 * แปลงวันเวลาปัจจุบันเป็นรูปแบบไทย (พ.ศ.)
 */
function getThaiTimestamp() {
  const now = new Date();
  const tz = 'Asia/Bangkok';
  const day = Utilities.formatDate(now, tz, 'dd');
  const month = Utilities.formatDate(now, tz, 'MM');
  const yearBE = parseInt(Utilities.formatDate(now, tz, 'yyyy'), 10) + 543;
  const time = Utilities.formatDate(now, tz, 'HH:mm:ss');
  return `${day}/${month}/${yearBE} ${time}`;
}

/**
 * ตรวจสอบสถานะการเชื่อมต่อ Google Sheet
 */
function pingConnection() {
  try {
    const sheet = getOrCreateSheet();
    return {
      success: true,
      status: 'online',
      sheetName: sheet.getName(),
      serverTime: getThaiTimestamp()
    };
  } catch (error) {
    return {
      success: false,
      status: 'offline',
      message: error.message
    };
  }
}

/**
 * ดึงข้อมูลนักศึกษาทั้งหมดและสรุปจำนวนแต่ละสี
 */
function getAllData() {
  try {
    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();

    const summary = {
      'สีแดง': { total: 0, present: 0, absent: 0 },
      'สีเหลือง': { total: 0, present: 0, absent: 0 },
      'สีเขียว': { total: 0, present: 0, absent: 0 },
      'สีฟ้า': { total: 0, present: 0, absent: 0 }
    };

    if (lastRow <= 1) {
      return {
        success: true,
        records: [],
        summary: summary,
        lastSync: getThaiTimestamp()
      };
    }

    const values = sheet.getRange(2, 1, lastRow - 1, 13).getDisplayValues();
    const records = [];

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      if (!row[0] && !row[1]) continue;

      const color = row[9] || '';
      const status = row[10] || 'มา';

      const item = {
        id: row[0],
        studentId: row[1],
        prefix: row[2],
        firstName: row[3],
        lastName: row[4],
        level: row[5],
        major: row[6],
        year: row[7],
        room: row[8],
        color: color,
        status: status,
        registeredAt: row[11],
        checkedAt: row[12]
      };

      records.push(item);

      if (summary[color]) {
        summary[color].total += 1;
        if (status === 'มา') {
          summary[color].present += 1;
        } else {
          summary[color].absent += 1;
        }
      }
    }

    // เรียงข้อมูลล่าสุดขึ้นก่อน
    records.reverse();

    return {
      success: true,
      records: records,
      summary: summary,
      lastSync: getThaiTimestamp()
    };
  } catch (error) {
    return {
      success: false,
      message: 'ไม่สามารถดึงข้อมูลจาก Google Sheet ได้: ' + error.message
    };
  }
}

/**
 * บันทึกข้อมูลการลงทะเบียนเข้าสี
 */
function registerStudent(formData) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    if (!formData) {
      return { success: false, message: 'ไม่พบข้อมูลที่ส่งมา' };
    }

    const studentId = String(formData.studentId || '').trim();
    if (!/^\d{11}$/.test(studentId)) {
      return { success: false, message: 'รหัสนักศึกษาต้องเป็นตัวเลข 11 หลักเท่านั้น' };
    }

    const prefix = String(formData.prefix || '').trim();
    const firstName = String(formData.firstName || '').trim();
    const lastName = String(formData.lastName || '').trim();
    const level = String(formData.level || '').trim();
    const major = String(formData.major || '').trim();
    const year = String(formData.year || '').trim();
    const room = String(formData.room || '').trim();
    const color = String(formData.color || '').trim();

    if (!prefix || !firstName || !lastName || !level || !major || !year || !room || !color) {
      return { success: false, message: 'กรุณากรอกข้อมูลให้ครบทุกช่อง' };
    }

    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();

    // ตรวจสอบรหัสนักศึกษาซ้ำ
    if (lastRow > 1) {
      const existingIds = sheet.getRange(2, 2, lastRow - 1, 1).getDisplayValues();
      for (let i = 0; i < existingIds.length; i++) {
        if (existingIds[i][0].trim() === studentId) {
          return {
            success: false,
            duplicate: true,
            message: `รหัสนักศึกษา ${studentId} ได้ลงทะเบียนในระบบแล้ว`
          };
        }
      }
    }

    const recordId = 'SD-' + Date.now() + '-' + Math.floor(Math.random() * 1000);
    const timestamp = getThaiTimestamp();
    const initialStatus = 'มา';

    const newRow = [
      recordId,
      "'" + studentId,
      prefix,
      firstName,
      lastName,
      level,
      major,
      year,
      room,
      color,
      initialStatus,
      timestamp,
      timestamp
    ];

    sheet.appendRow(newRow);
    const insertedRow = sheet.getLastRow();
    sheet.getRange(insertedRow, 2).setNumberFormat('@').setValue(studentId);

    return {
      success: true,
      message: 'ลงทะเบียนและเช็คชื่อเข้าร่วมกิจกรรมสำเร็จ!',
      record: {
        id: recordId,
        studentId: studentId,
        prefix: prefix,
        firstName: firstName,
        lastName: lastName,
        level: level,
        major: major,
        year: year,
        room: room,
        color: color,
        status: initialStatus,
        registeredAt: timestamp,
        checkedAt: timestamp
      }
    };
  } catch (error) {
    return {
      success: false,
      message: 'เกิดข้อผิดพลาดในการบันทึกข้อมูล: ' + error.message
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * อัปเดตสถานะการเข้าร่วมกิจกรรม (มา / ไม่มา) พร้อมบันทึกวันเวลาล่าสุด
 */
function updateAttendanceStatus(recordId, newStatus) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    if (newStatus !== 'มา' && newStatus !== 'ไม่มา') {
      return { success: false, message: 'สถานะไม่ถูกต้อง' };
    }

    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: false, message: 'ไม่พบข้อมูลในตาราง' };
    }

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    let targetRow = -1;

    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === recordId) {
        targetRow = i + 2;
        break;
      }
    }

    if (targetRow === -1) {
      return { success: false, message: 'ไม่พบรายการที่ต้องการอัปเดต' };
    }

    const checkedAt = getThaiTimestamp();
    sheet.getRange(targetRow, 11).setValue(newStatus);
    sheet.getRange(targetRow, 13).setValue(checkedAt);

    return {
      success: true,
      message: `อัปเดตสถานะเป็น "${newStatus}" เรียบร้อยแล้ว`,
      id: recordId,
      status: newStatus,
      checkedAt: checkedAt
    };
  } catch (error) {
    return {
      success: false,
      message: 'เกิดข้อผิดพลาดในการอัปเดตสถานะ: ' + error.message
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบข้อมูลรายชื่อ (สำหรับผู้ดูแลระบบ)
 */
function deleteStudentRecord(recordId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return { success: false, message: 'ไม่พบข้อมูลในตาราง' };
    }

    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    let targetRow = -1;

    for (let i = 0; i < ids.length; i++) {
      if (ids[i][0] === recordId) {
        targetRow = i + 2;
        break;
      }
    }

    if (targetRow === -1) {
      return { success: false, message: 'ไม่พบรายการที่ต้องการลบ' };
    }

    sheet.deleteRow(targetRow);

    return {
      success: true,
      message: 'ลบข้อมูลเรียบร้อยแล้ว',
      id: recordId
    };
  } catch (error) {
    return {
      success: false,
      message: 'เกิดข้อผิดพลาดในการลบข้อมูล: ' + error.message
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ตรวจสอบการเข้าสู่ระบบผู้ดูแลระบบ (Admin)
 */
function verifyAdminLogin(username, password) {
  const user = String(username || '').trim();
  const pass = String(password || '').trim();

  if (ADMIN_ACCOUNTS[user] && ADMIN_ACCOUNTS[user] === pass) {
    return {
      success: true,
      username: user,
      message: 'เข้าสู่ระบบผู้ดูแลระบบสำเร็จ'
    };
  }

  return {
    success: false,
    message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง'
  };
}
