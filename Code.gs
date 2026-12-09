/**
 * ระบบบันทึกกิจกรรมลูกเสือสามัญรุ่นใหญ่ และเนตรนารีสามัญรุ่นใหญ่ ม.1-3 โรงเรียนจอมทอง
 * Back-end API สำหรับเชื่อมต่อหน้าเว็บ GitHub Pages เข้ากับ Google Sheets และ Google Drive
 * SHEET_ID: 1e6P8XsSK26LBBTve6q5SIUJ3mjM5UUC3OteyDT24gYE
 * พัฒนาโดย ครูปัง :: ประจักษ์ ศรีวิทะ © 2026
 */

const SHEET_ID = '1e6P8XsSK26LBBTve6q5SIUJ3mjM5UUC3OteyDT24gYE';
const APP_TITLE = 'ระบบบันทึกกิจกรรมลูกเสือสามัญรุ่นใหญ่ และเนตรนารีสามัญรุ่นใหญ่ ม.1-3 โรงเรียนจอมทอง';
const DRIVE_FOLDER_NAME = '161jX2VEliVOl5uytFKEbrBMOsY4A-Glm';

/**
 * รองรับการตรวจสอบสถานะ API ผ่านเบราว์เซอร์ (GET)
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.ui === '1') {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle(APP_TITLE)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return ContentService.createTextOutput(
    JSON.stringify({
      status: 'online',
      sheetId: SHEET_ID,
      message: 'Chom Thong Scout API Ready'
    })
  ).setMimeType(ContentService.MimeType.JSON);
}

/**
 * รับคำสั่งจากหน้าเว็บ GitHub Pages (POST JSON)
 */
function doPost(e) {
  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(rawBody);
    const action = payload.action;
    const args = payload.args || [];
    let result;

    switch (action) {
      case 'authenticateUser':
        result = authenticateUser(args[0], args[1]);
        break;
      case 'getInitialData':
        result = getInitialData();
        break;
      case 'syncStudentsToSheet':
        result = syncStudentsToSheet(args[0]);
        break;
      case 'syncRecordsToSheet':
        result = syncRecordsToSheet(args[0], args[1]);
        break;
      case 'savePdfReportToDrive':
        result = savePdfReportToDrive(args[0], args[1]);
        break;
      default:
        result = { status: 'error', message: 'ไม่พบคำสั่ง API: ' + action };
    }

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ status: 'error', message: err.toString() })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * เปิดฐานข้อมูลจาก SHEET_ID และสร้างชีตย่อยทั้ง 4 ชีตอัตโนมัติหากยังไม่มี
 */
function getOrCreateDatabase() {
  const ss = SpreadsheetApp.openById(SHEET_ID);

  // 1. ชีตข้อมูลครูผู้กำกับ (Teachers)
  let teacherSheet = ss.getSheetByName('Teachers');
  if (!teacherSheet) {
    teacherSheet = ss.insertSheet('Teachers');
    teacherSheet.appendRow(['Username', 'Password', 'ชื่อ - สกุล', 'ตำแหน่ง']);
    teacherSheet.getRange('A1:D1').setFontWeight('bold').setBackground('#0c4a6e').setFontColor('#ffffff');
    teacherSheet.setFrozenRows(1);
    teacherSheet.getRange('A2:B2').setNumberFormat('@');
    teacherSheet.appendRow(['0301', '0301', 'นายประจักษ์  ศรีวิทะ', 'ครูผู้กำกับลูกเสือ']);
  }

  // 2. ชีตรายชื่อลูกเสือ-เนตรนารี (Students)
  let studentSheet = ss.getSheetByName('Students');
  if (!studentSheet) {
    studentSheet = ss.insertSheet('Students');
    studentSheet.appendRow(['เลขที่', 'รหัสประจำตัว', 'ชื่อ - สกุล', 'ชั้น', 'ห้อง', 'หมู่', 'กอง', 'ผกก.']);
    studentSheet.getRange('A1:H1').setFontWeight('bold').setBackground('#0284c7').setFontColor('#ffffff');
    studentSheet.setFrozenRows(1);
    studentSheet.getRange('B2:B2').setNumberFormat('@');
    studentSheet.appendRow([1, '24032', 'เด็กชายธนพล ใจมณี', 'ม.1', '1', '1', '1', 'นายประจักษ์  ศรีวิทะ']);
  }

  // 3. ชีตคะแนนและผลการประเมิน (Scores)
  let scoreSheet = ss.getSheetByName('Scores');
  if (!scoreSheet) {
    scoreSheet = ss.insertSheet('Scores');
    scoreSheet.appendRow([
      'รหัสประจำตัว', 'สถานะเข้าค่าย', 'เดินทางไกล(20)_JSON', 'ชาวค่าย1(10)_JSON',
      'สูทกรรม(10)_JSON', 'ชาวค่าย2(10)_JSON', 'รอบกองไฟ(20)_JSON', 'ผจญภัย(20)_JSON',
      'บุกเบิก(10)_JSON', 'รับส่งสิ่งของ_JSON', 'อัปเดตล่าสุด'
    ]);
    scoreSheet.getRange('A1:K1').setFontWeight('bold').setBackground('#0d9488').setFontColor('#ffffff');
    scoreSheet.setFrozenRows(1);
  }

  // 4. ชีตตั้งค่าหัวเอกสารแต่ละฐาน (MetaSettings)
  let metaSheet = ss.getSheetByName('MetaSettings');
  if (!metaSheet) {
    metaSheet = ss.insertSheet('MetaSettings');
    metaSheet.appendRow(['Key', 'Value_JSON']);
    metaSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#0369a1').setFontColor('#ffffff');
    metaSheet.setFrozenRows(1);
  }

  return ss;
}

/**
 * ตรวจสอบการเข้าสู่ระบบ (Login) สำหรับทั้ง ครู (Teacher) และ นักเรียน (Student)
 */
function authenticateUser(username, password) {
  try {
    const u = String(username || '').replace(/^'/, '').trim();
    const p = String(password || '').replace(/^'/, '').trim();

    if (!u || !p) {
      return { status: 'error', message: 'กรุณากรอก Username และ Password ให้ครบถ้วน' };
    }

    const ss = getOrCreateDatabase();

    // 1. ตรวจสอบจากชีต Teachers
    const teacherSheet = ss.getSheetByName('Teachers');
    const teacherRows = teacherSheet.getDataRange().getValues();
    for (let i = 1; i < teacherRows.length; i++) {
      const dbUser = String(teacherRows[i][0] || '').replace(/^'/, '').trim();
      const dbPass = String(teacherRows[i][1] || '').replace(/^'/, '').trim();
      if (dbUser === u && dbPass === p) {
        return {
          status: 'success',
          role: 'teacher',
          user: {
            username: dbUser,
            name: String(teacherRows[i][2] || '').trim(),
            position: String(teacherRows[i][3] || 'ครูผู้กำกับลูกเสือ').trim()
          }
        };
      }
    }

    // 2. ตรวจสอบจากชีต Students (ใช้รหัสประจำตัวเป็นทั้ง Username และ Password)
    const studentSheet = ss.getSheetByName('Students');
    const studentRows = studentSheet.getDataRange().getValues();
    for (let i = 1; i < studentRows.length; i++) {
      const sid = String(studentRows[i][1] || '').replace(/^'/, '').trim();
      if (sid && sid === u && sid === p) {
        return {
          status: 'success',
          role: 'student',
          user: {
            username: sid,
            id: sid,
            no: Number(studentRows[i][0]) || i,
            name: String(studentRows[i][2] || '').trim(),
            grade: String(studentRows[i][3] || '').trim(),
            room: String(studentRows[i][4] || '').trim(),
            patrol: String(studentRows[i][5] || '').trim(),
            troop: String(studentRows[i][6] || '').trim(),
            leader: String(studentRows[i][7] || '').trim()
          }
        };
      }
    }

    return { status: 'error', message: 'ชื่อผู้ใช้ (Username) หรือรหัสผ่าน (Password) ไม่ถูกต้อง' };
  } catch (e) {
    return { status: 'error', message: 'เกิดข้อผิดพลาดในการเชื่อมต่อชีต: ' + e.toString() };
  }
}

/**
 * โหลดข้อมูลทั้งหมดจาก Google Sheets ไปยังหน้าเว็บแอป
 */
function getInitialData() {
  try {
    const ss = getOrCreateDatabase();
    const studentSheet = ss.getSheetByName('Students');
    const scoreSheet = ss.getSheetByName('Scores');
    const metaSheet = ss.getSheetByName('MetaSettings');

    const studentRows = studentSheet.getDataRange().getValues();
    const students = [];
    for (let i = 1; i < studentRows.length; i++) {
      if (!studentRows[i][1]) continue;
      students.push({
        no: Number(studentRows[i][0]) || i,
        id: String(studentRows[i][1]).replace(/^'/, '').trim(),
        name: String(studentRows[i][2]).trim(),
        grade: String(studentRows[i][3]).trim(),
        room: String(studentRows[i][4]).trim(),
        patrol: String(studentRows[i][5]).trim(),
        troop: String(studentRows[i][6]).trim(),
        leader: String(studentRows[i][7]).trim()
      });
    }

    const scoreRows = scoreSheet.getDataRange().getValues();
    const records = {};
    for (let i = 1; i < scoreRows.length; i++) {
      const sid = String(scoreRows[i][0]).replace(/^'/, '').trim();
      if (!sid) continue;
      records[sid] = {
        attendance: scoreRows[i][1] || 'เข้าร่วมกิจกรรม',
        hiking: safeParseJSON(scoreRows[i][2], null),
        camp1: safeParseJSON(scoreRows[i][3], null),
        cooking: safeParseJSON(scoreRows[i][4], null),
        camp2: safeParseJSON(scoreRows[i][5], null),
        campfire: safeParseJSON(scoreRows[i][6], null),
        adventure: safeParseJSON(scoreRows[i][7], null),
        pioneering: safeParseJSON(scoreRows[i][8], null),
        logistics: safeParseJSON(scoreRows[i][9], null)
      };
    }

    const metaRows = metaSheet.getDataRange().getValues();
    let meta = {};
    for (let i = 1; i < metaRows.length; i++) {
      if (metaRows[i][0] === 'FORM_META') {
        meta = safeParseJSON(metaRows[i][1], {});
      }
    }

    return {
      status: 'success',
      sheetUrl: ss.getUrl(),
      students: students,
      records: records,
      meta: meta
    };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

/**
 * บันทึกข้อมูลรายชื่อลูกเสือแบบ Batch ลงชีต Students
 */
function syncStudentsToSheet(students) {
  try {
    const ss = getOrCreateDatabase();
    const sheet = ss.getSheetByName('Students');
    sheet.clearContents();
    sheet.appendRow(['เลขที่', 'รหัสประจำตัว', 'ชื่อ - สกุล', 'ชั้น', 'ห้อง', 'หมู่', 'กอง', 'ผกก.']);
    sheet.getRange('A1:H1').setFontWeight('bold').setBackground('#0284c7').setFontColor('#ffffff');

    if (students && students.length > 0) {
      const rows = students.map(s => [
        Number(s.no) || 0,
        String(s.id || '').trim(),
        String(s.name || '').trim(),
        String(s.grade || '').trim(),
        String(s.room || '').trim(),
        String(s.patrol || '').trim(),
        String(s.troop || '').trim(),
        String(s.leader || '').trim()
      ]);
      const dataRange = sheet.getRange(2, 1, rows.length, 8);
      sheet.getRange(2, 2, rows.length, 1).setNumberFormat('@');
      sheet.getRange(2, 5, rows.length, 3).setNumberFormat('@');
      dataRange.setValues(rows);
    }
    return { status: 'success', count: students.length };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

/**
 * บันทึกข้อมูลคะแนนและหัวเอกสารลงชีต Scores และ MetaSettings
 */
function syncRecordsToSheet(records, meta) {
  try {
    const ss = getOrCreateDatabase();
    const scoreSheet = ss.getSheetByName('Scores');
    const metaSheet = ss.getSheetByName('MetaSettings');
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    scoreSheet.clearContents();
    scoreSheet.appendRow([
      'รหัสประจำตัว', 'สถานะเข้าค่าย', 'เดินทางไกล(20)_JSON', 'ชาวค่าย1(10)_JSON',
      'สูทกรรม(10)_JSON', 'ชาวค่าย2(10)_JSON', 'รอบกองไฟ(20)_JSON', 'ผจญภัย(20)_JSON',
      'บุกเบิก(10)_JSON', 'รับส่งสิ่งของ_JSON', 'อัปเดตล่าสุด'
    ]);
    scoreSheet.getRange('A1:K1').setFontWeight('bold').setBackground('#0d9488').setFontColor('#ffffff');

    const keys = Object.keys(records || {});
    if (keys.length > 0) {
      const rows = keys.map(sid => {
        const r = records[sid] || {};
        return [
          String(sid),
          r.attendance || 'เข้าร่วมกิจกรรม',
          JSON.stringify(r.hiking || null),
          JSON.stringify(r.camp1 || null),
          JSON.stringify(r.cooking || null),
          JSON.stringify(r.camp2 || null),
          JSON.stringify(r.campfire || null),
          JSON.stringify(r.adventure || null),
          JSON.stringify(r.pioneering || null),
          JSON.stringify(r.logistics || null),
          nowStr
        ];
      });
      scoreSheet.getRange(2, 1, rows.length, 1).setNumberFormat('@');
      scoreSheet.getRange(2, 1, rows.length, 11).setValues(rows);
    }

    metaSheet.clearContents();
    metaSheet.appendRow(['Key', 'Value_JSON']);
    metaSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#0369a1').setFontColor('#ffffff');
    metaSheet.appendRow(['FORM_META', JSON.stringify(meta || {})]);

    return { status: 'success', timestamp: nowStr, sheetUrl: ss.getUrl() };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

/**
 * สร้างไฟล์รายงาน PDF (แนวนอน) และบันทึกลง Google Drive อัตโนมัติ
 */
function savePdfReportToDrive(reportTitle, htmlBody) {
  try {
    const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
    const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(DRIVE_FOLDER_NAME);

    const fullHtml = `
      <!DOCTYPE html>
      <html>
      <head>
        <meta charset="UTF-8">
        <style>
          @page { size: A4 landscape; margin: 10mm; }
          body { font-family: 'Sarabun', sans-serif; font-size: 12px; color: #000; }
          table { width: 100%; border-collapse: collapse; margin-top: 8px; }
          th, td { border: 1px solid #000; padding: 5px 6px; text-align: center; vertical-align: middle; }
          th { background-color: #e0f2fe; font-weight: bold; }
          .text-left { text-align: left; }
          .header-box { text-align: center; line-height: 1.5; margin-bottom: 8px; }
          .notes-box { margin-top: 8px; font-size: 11px; line-height: 1.4; }
        </style>
      </head>
      <body>${htmlBody}</body>
      </html>
    `;

    const timestamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmm');
    const fileName = `${reportTitle}_${timestamp}.pdf`;
    const blob = Utilities.newBlob(fullHtml, 'text/html', 'temp.html').getAs('application/pdf').setName(fileName);
    const file = folder.createFile(blob);

    return {
      status: 'success',
      fileName: fileName,
      fileUrl: file.getUrl(),
      folderUrl: folder.getUrl()
    };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

function safeParseJSON(str, fallback) {
  try {
    if (!str || str === 'null') return fallback;
    return JSON.parse(str);
  } catch (e) {
    return fallback;
  }
}
