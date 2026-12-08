/**
 * ระบบบันทึกกิจกรรมลูกเสือสามัญรุ่นใหญ่ และเนตรนารีสามัญรุ่นใหญ่ ม.1-3 โรงเรียนจอมทอง
 * แสดงผลเลขอราบิกทั้งระบบ + เชื่อมต่อ Google Sheets และ Google Drive
 * พัฒนาโดย ครูปัง :: ประจักษ์ ศรีวิทะ © 2026
 */

const APP_TITLE = 'ระบบบันทึกกิจกรรมลูกเสือสามัญรุ่นใหญ่ และเนตรนารีสามัญรุ่นใหญ่ ม.1-3 โรงเรียนจอมทอง';
const DB_NAME = 'ฐานข้อมูลลูกเสือ_เนตรนารี_ม1-3_โรงเรียนจอมทอง_2570';
const DRIVE_FOLDER_NAME = 'รายงานกิจกรรมลูกเสือ_โรงเรียนจอมทอง';

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * เชื่อมต่อหรือสร้างฐานข้อมูล Google Sheets อัตโนมัติ
 */
function getOrCreateDatabase() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SCOUT_DB_ID');
  let ss = null;

  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (err) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.getActiveSpreadsheet();
  }

  if (!ss) {
    ss = SpreadsheetApp.create(DB_NAME);
    props.setProperty('SCOUT_DB_ID', ss.getId());
  } else {
    props.setProperty('SCOUT_DB_ID', ss.getId());
  }

  // 1. ชีตรายชื่อลูกเสือ-เนตรนารี
  let studentSheet = ss.getSheetByName('Students');
  if (!studentSheet) {
    studentSheet = ss.insertSheet('Students');
    studentSheet.appendRow(['เลขที่', 'รหัสประจำตัว', 'ชื่อ - สกุล', 'ชั้น', 'ห้อง', 'หมู่', 'กอง', 'ผกก.']);
    studentSheet.getRange('A1:H1').setFontWeight('bold').setBackground('#0284c7').setFontColor('#ffffff');
    studentSheet.setFrozenRows(1);
  }

  // 2. ชีตคะแนนและผลการประเมิน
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

  // 3. ชีตตั้งค่าหัวเอกสารแต่ละฐาน
  let metaSheet = ss.getSheetByName('MetaSettings');
  if (!metaSheet) {
    metaSheet = ss.insertSheet('MetaSettings');
    metaSheet.appendRow(['Key', 'Value_JSON']);
    metaSheet.getRange('A1:B1').setFontWeight('bold').setBackground('#0369a1').setFontColor('#ffffff');
    metaSheet.setFrozenRows(1);
  }

  // ลบ Sheet1 เริ่มต้นหากไม่ได้ใช้งาน
  const defaultSheet = ss.getSheetByName('Sheet1') || ss.getSheetByName('แผ่นที่1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  return ss;
}

/**
 * โหลดข้อมูลทั้งหมดไปยังหน้าเว็บแอป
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
        id: String(studentRows[i][1]),
        name: String(studentRows[i][2]),
        grade: String(studentRows[i][3]),
        room: String(studentRows[i][4]),
        patrol: String(studentRows[i][5]),
        troop: String(studentRows[i][6]),
        leader: String(studentRows[i][7])
      });
    }

    const scoreRows = scoreSheet.getDataRange().getValues();
    const records = {};
    for (let i = 1; i < scoreRows.length; i++) {
      const sid = String(scoreRows[i][0]);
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
 * บันทึกข้อมูลรายชื่อลูกเสือลง Google Sheets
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
        s.no, String(s.id), s.name, s.grade, s.room, String(s.patrol), String(s.troop), s.leader
      ]);
      sheet.getRange(2, 1, rows.length, 8).setValues(rows);
    }
    return { status: 'success', count: students.length };
  } catch (e) {
    return { status: 'error', message: e.toString() };
  }
}

/**
 * บันทึกข้อมูลคะแนนและหัวเอกสารลง Google Sheets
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
