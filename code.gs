const SHEET_ID = '1cdVGZF9Q-znKcx_HnOkoX-NL1mkrChdxVXKQYoRmjww';
const SHEET_NAME = 'Registrations';

const HEADERS = [
  'timestamp_reg',
  'student_id',
  'prefix',
  'first_name',
  'last_name',
  'level',
  'major',
  'year',
  'room',
  'color',
  'attendance_status',
  'attendance_datetime'
];

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : '';

    if (action === 'getData') {
      const data = getAllRecords();
      return createJsonResponse({
        success: true,
        status: 'online',
        sheetId: SHEET_ID,
        count: data.length,
        data: data
      });
    }

    if (action === 'ping') {
      getOrCreateSheet();
      return createJsonResponse({
        success: true,
        status: 'online',
        sheetId: SHEET_ID,
        serverTime: formatThaiDateTime(new Date())
      });
    }

    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('ระบบเช็คชื่อกิจกรรมกีฬาสี 2026 | Com&IT NEWs')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
  } catch (err) {
    if (e && e.parameter && e.parameter.action) {
      return createJsonResponse({
        success: false,
        status: 'offline',
        message: err.message || 'เกิดข้อผิดพลาดในการเชื่อมต่อ Google Sheet'
      });
    }
    return HtmlService.createHtmlOutput('<h3>เกิดข้อผิดพลาดของระบบ: ' + err.message + '</h3>');
  }
}

function doPost(e) {
  try {
    let payload = {};

    if (e && e.postData && e.postData.contents) {
      const raw = String(e.postData.contents).trim();
      if (raw.startsWith('{')) {
        payload = JSON.parse(raw);
      } else if (raw.includes('=')) {
        raw.split('&').forEach(pair => {
          const idx = pair.indexOf('=');
          if (idx > -1) {
            const k = decodeURIComponent(pair.slice(0, idx).replace(/\+/g, ' '));
            const v = decodeURIComponent(pair.slice(idx + 1).replace(/\+/g, ' '));
            payload[k] = v;
          }
        });
      }
    }

    if (e && e.parameter) {
      Object.keys(e.parameter).forEach(key => {
        if (payload[key] === undefined || payload[key] === '') {
          payload[key] = e.parameter[key];
        }
      });
    }

    const action = String(payload.action || '').trim();

    if (!action) {
      throw new Error('ไม่พบข้อมูลที่ส่งมา');
    }

    if (action === 'register') {
      const result = registerStudent(payload);
      return createJsonResponse({
        success: true,
        status: 'online',
        message: result.message,
        record: result.record
      });
    }

    if (action === 'updateAttendance') {
      const updated = updateAttendanceStatus(payload);
      return createJsonResponse({
        success: true,
        status: 'online',
        message: updated.message,
        record: updated.record
      });
    }

    if (action === 'deleteRecord') {
      const deleted = deleteStudentRecord(payload);
      return createJsonResponse({
        success: true,
        status: 'online',
        message: deleted.message
      });
    }

    return createJsonResponse({
      success: false,
      status: 'offline',
      message: 'ไม่รองรับคำสั่ง action ที่ระบุ: ' + action
    });
  } catch (err) {
    return createJsonResponse({
      success: false,
      status: 'offline',
      message: err.message || 'ไม่พบข้อมูลที่ส่งมา'
    });
  }
}

function createJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold')
      .setBackground('#0f172a')
      .setFontColor('#ffffff');
  }
  return sheet;
}

function formatThaiDateTime(dateObj) {
  const d = dateObj instanceof Date ? dateObj : new Date();
  const tz = 'Asia/Bangkok';
  const thaiMonths = [
    'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
    'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
  ];
  const day = Number(Utilities.formatDate(d, tz, 'd'));
  const monthIdx = Number(Utilities.formatDate(d, tz, 'M')) - 1;
  const buddhistYear = Number(Utilities.formatDate(d, tz, 'yyyy')) + 543;
  const timeStr = Utilities.formatDate(d, tz, 'HH:mm:ss');
  return day + ' ' + thaiMonths[monthIdx] + ' ' + buddhistYear + ' เวลา ' + timeStr + ' น.';
}

function registerStudent(payload) {
  const studentId = String(payload.student_id || '').trim();
  const prefix = String(payload.prefix || '').trim();
  const firstName = String(payload.first_name || '').trim();
  const lastName = String(payload.last_name || '').trim();
  const level = String(payload.level || '').trim();
  const major = String(payload.major || '').trim();
  const year = String(payload.year || '').trim();
  const room = String(payload.room || '').trim();
  const color = String(payload.color || '').trim();

  if (!/^\d{11}$/.test(studentId)) {
    throw new Error('รหัสนักศึกษาต้องเป็นตัวเลข 11 หลักเท่านั้น');
  }
  if (!['นาย', 'นางสาว'].includes(prefix)) {
    throw new Error('กรุณาเลือกคำนำหน้าชื่อให้ถูกต้อง');
  }
  if (!firstName || !lastName) {
    throw new Error('กรุณากรอกชื่อและนามสกุลให้ครบถ้วน');
  }
  if (!['ปวช.', 'ปวส.'].includes(level)) {
    throw new Error('กรุณาเลือกระดับชั้น ปวช. หรือ ปวส.');
  }
  if (!major || !year || !room) {
    throw new Error('กรุณาระบุสาขาวิชา ชั้นปี และห้องให้ครบถ้วน');
  }
  if (!['สีแดง', 'สีเหลือง', 'สีเขียว', 'สีฟ้า'].includes(color)) {
    throw new Error('กรุณาเลือกสีประจำกลุ่มให้ถูกต้อง');
  }

  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();

  if (lastRow > 1) {
    const existingIds = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    for (let i = 0; i < existingIds.length; i++) {
      if (String(existingIds[i][0] || '').replace(/^'/, '').trim() === studentId) {
        throw new Error('รหัสนักศึกษา ' + studentId + ' ได้ลงทะเบียนเข้าสีไว้ในระบบแล้ว');
      }
    }
  }

  const now = new Date();
  const regStamp = formatThaiDateTime(now);
  const initialStatus = 'ไม่มา';
  const initialAttendanceTime = '-';

  const rowValues = [
    regStamp,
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
    initialAttendanceTime
  ];

  sheet.appendRow(rowValues);

  return {
    message: 'ลงทะเบียนเข้า' + color + 'สำเร็จเรียบร้อยแล้ว',
    record: {
      rowIndex: sheet.getLastRow(),
      timestamp_reg: regStamp,
      student_id: studentId,
      prefix: prefix,
      first_name: firstName,
      last_name: lastName,
      level: level,
      major: major,
      year: year,
      room: room,
      color: color,
      attendance_status: initialStatus,
      attendance_datetime: initialAttendanceTime
    }
  };
}

function getAllRecords() {
  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }
  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const records = [];

  for (let i = 0; i < values.length; i++) {
    const r = values[i];
    const cleanStudentId = String(r[1] || '').replace(/^'/, '').trim();
    if (!cleanStudentId && !String(r[3] || '').trim()) continue;

    records.push({
      rowIndex: i + 2,
      timestamp_reg: String(r[0] || ''),
      student_id: cleanStudentId,
      prefix: String(r[2] || ''),
      first_name: String(r[3] || ''),
      last_name: String(r[4] || ''),
      level: String(r[5] || ''),
      major: String(r[6] || ''),
      year: String(r[7] || ''),
      room: String(r[8] || ''),
      color: String(r[9] || ''),
      attendance_status: String(r[10] || 'ไม่มา'),
      attendance_datetime: String(r[11] || '-')
    });
  }

  return records;
}

function updateAttendanceStatus(payload) {
  const studentId = String(payload.student_id || '').trim();
  const status = String(payload.attendance_status || '').trim();

  if (!studentId) {
    throw new Error('ไม่พบรหัสนักศึกษาที่ต้องการอัปเดตสถานะ');
  }
  if (!['มา', 'ไม่มา'].includes(status)) {
    throw new Error('สถานะการเช็คชื่อต้องเป็น "มา" หรือ "ไม่มา" เท่านั้น');
  }

  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    throw new Error('ไม่พบข้อมูลในชีต');
  }

  const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  let targetRow = -1;

  for (let i = 0; i < ids.length; i++) {
    const cleanId = String(ids[i][0] || '').replace(/^'/, '').trim();
    if (cleanId === studentId) {
      targetRow = i + 2;
      break;
    }
  }

  if (targetRow === -1) {
    throw new Error('ไม่พบข้อมูลนักศึกษารหัส ' + studentId);
  }

  const attendanceTime = status === 'มา'
    ? formatThaiDateTime(new Date())
    : 'ยกเลิกเช็คชื่อ (' + formatThaiDateTime(new Date()) + ')';
  sheet.getRange(targetRow, 11).setValue(status);
  sheet.getRange(targetRow, 12).setValue(attendanceTime);

  const rowData = sheet.getRange(targetRow, 1, 1, HEADERS.length).getValues()[0];

  return {
    message: 'อัปเดตสถานะของ ' + rowData[2] + rowData[3] + ' ' + rowData[4] + ' เป็น "' + status + '" แล้ว',
    record: {
      rowIndex: targetRow,
      timestamp_reg: String(rowData[0] || ''),
      student_id: String(rowData[1] || '').replace(/^'/, '').trim(),
      prefix: String(rowData[2] || ''),
      first_name: String(rowData[3] || ''),
      last_name: String(rowData[4] || ''),
      level: String(rowData[5] || ''),
      major: String(rowData[6] || ''),
      year: String(rowData[7] || ''),
      room: String(rowData[8] || ''),
      color: String(rowData[9] || ''),
      attendance_status: String(rowData[10] || 'ไม่มา'),
      attendance_datetime: String(rowData[11] || '-')
    }
  };
}

function deleteStudentRecord(payload) {
  const studentId = String(payload.student_id || '').trim();
  if (!studentId) {
    throw new Error('ไม่พบรหัสนักศึกษาที่ต้องการลบ');
  }

  const sheet = getOrCreateSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    throw new Error('ไม่พบข้อมูลในระบบ');
  }

  const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    const cleanId = String(ids[i][0] || '').replace(/^'/, '').trim();
    if (cleanId === studentId) {
      sheet.deleteRow(i + 2);
      return {
        message: 'ลบข้อมูลรหัสนักศึกษา ' + studentId + ' เรียบร้อยแล้ว'
      };
    }
  }

  throw new Error('ไม่พบข้อมูลรหัสนักศึกษา ' + studentId);
}

// =========================================================================
// google.script.run BRIDGE FUNCTIONS
// =========================================================================
function apiPing() {
  getOrCreateSheet();
  return {
    success: true,
    status: 'online',
    sheetId: SHEET_ID,
    serverTime: formatThaiDateTime(new Date())
  };
}

function apiGetAllData() {
  const data = getAllRecords();
  return {
    success: true,
    status: 'online',
    sheetId: SHEET_ID,
    count: data.length,
    data: data
  };
}

function apiRegister(payload) {
  const result = registerStudent(payload || {});
  return {
    success: true,
    status: 'online',
    message: result.message,
    record: result.record
  };
}

function apiUpdateAttendance(payload) {
  const updated = updateAttendanceStatus(payload || {});
  return {
    success: true,
    status: 'online',
    message: updated.message,
    record: updated.record
  };
}

function apiDeleteRecord(payload) {
  const deleted = deleteStudentRecord(payload || {});
  return {
    success: true,
    status: 'online',
    message: deleted.message
  };
}
