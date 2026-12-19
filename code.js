/**
 * ============================================================================
 * ระบบตรวจข้อสอบและสร้างกระดาษคำตอบอัจฉริยะ (OMR Scanner Web App)
 * Backend: Google Apps Script (Code.js)
 * เชื่อมต่อฐานข้อมูล Google Sheets และ Google Drive API (โลโก้ & OCR)
 * รองรับทั้งการรันผ่าน Google Apps Script Web App โดยตรง และโหมด REST API (doPost)
 * กรณีแยก Frontend ไปโฮสต์บน HTTPS ภายนอก (GitHub Pages / Netlify) เพื่อเปิดกล้องสด
 * ============================================================================
 */

// ==================== ตั้งค่าระดับบนสุดของระบบ ====================
const SHEET_ID = '1xa68c_FxSsDB0g7XFZ7VPyCtgo0VKum_i5q06tziE0w';
const LOGO_ID = '102B0UxT9cu2nbth7KbltlbJaMyvFJ12V'; // สำหรับแสดงบนหัวกระดาษคำตอบและหัวเว็บ
const FOLDER_ID = '1fhq1lZZeDNWDi0yeci5kroBiDXOe_p6n?usp'; // สำหรับเก็บไฟล์ข้อสอบที่อัปโหลดชั่วคราว

// ชื่อชีตฐานข้อมูล
const SHEET_EXAMS = 'Exams';
const SHEET_RESULTS = 'Results';
const SHEET_STUDENTS = 'Students';

// หัวคอลัมน์มาตรฐานของแต่ละชีต
const HEADERS_EXAMS = [
  'ExamID',
  'Title',
  'Subject',
  'TotalQuestions',
  'ChoicesPerQuestion',
  'AnswerKeyJSON',
  'ScorePerItem',
  'CreatedAt',
  'ChoiceStyle',
  'QuestionMetaJSON'
];

const HEADERS_RESULTS = [
  'ScanID',
  'ExamID',
  'StudentID',
  'StudentName',
  'Score',
  'TotalScore',
  'StudentAnswersJSON',
  'ScannedAt'
];

const HEADERS_STUDENTS = [
  'StudentID',
  'StudentName',
  'Classroom',
  'SeatNumber'
];

/**
 * จุดเริ่มต้นของ Web App (รองรับทั้งหน้าเว็บ Index.html และเรียกดูข้อมูลแบบ JSON API)
 */
function doGet(e) {
  try {
    // รองรับการเรียกข้อมูลแบบ REST API กรณีโฮสต์ Index.html บนเว็บภายนอกเพื่อเปิดกล้องสด
    if (e && e.parameter && e.parameter.action) {
      return handleApiRequest_(e.parameter.action, e.parameter);
    }

    const template = HtmlService.createTemplateFromFile('Index');
    return template
      .evaluate()
      .setTitle('ระบบตรวจข้อสอบและสร้างกระดาษคำตอบอัจฉริยะ (OMR Scanner)')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:24px;color:#991b1b;">' +
      '<h2>เกิดข้อผิดพลาดในการโหลดเว็บแอปพลิเคชัน</h2>' +
      '<p>' + escapeHtml_(err.message) + '</p></div>'
    );
  }
}

/**
 * รองรับคำขอ POST แบบ JSON จาก Frontend ภายนอก (เช่น GitHub Pages / Netlify)
 * ช่วยให้เปิดกล้อง Live Camera ได้ 100% โดยไม่ติดข้อจำกัด iframe ของ Google Apps Script
 */
function doPost(e) {
  try {
    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);
    const action = body.action || '';
    const args = Array.isArray(body.args) ? body.args : [];
    return handleApiRequest_(action, { args: args });
  } catch (err) {
    return jsonResponse_({
      success: false,
      error: 'ไม่สามารถประมวลผลคำขอ API ได้: ' + err.message
    });
  }
}

/**
 * ตัวกระจายคำสั่งสำหรับโหมด REST API
 */
function handleApiRequest_(action, params) {
  try {
    const args = params.args || [];
    let result;
    switch (action) {
      case 'getInitialData':
        result = getInitialData();
        break;
      case 'setupDatabase':
        result = setupDatabase();
        break;
      case 'saveExam':
        result = saveExam(args[0]);
        break;
      case 'deleteExam':
        result = deleteExam(args[0] || params.examId);
        break;
      case 'getExamResults':
        result = getExamResults(args[0] || params.examId);
        break;
      case 'saveScanResult':
        result = saveScanResult(args[0]);
        break;
      case 'deleteScanResult':
        result = deleteScanResult(args[0] || params.scanId);
        break;
      case 'saveStudentsBulk':
        result = saveStudentsBulk(args[0]);
        break;
      case 'extractTextWithDriveOCR':
        result = extractTextWithDriveOCR(args[0], args[1], args[2]);
        break;
      default:
        result = { success: false, error: 'ไม่พบคำสั่ง API: ' + action };
    }
    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_({ success: false, error: err.message });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * เชื่อมต่อ Spreadsheet ตาม SHEET_ID (หากยังไม่ระบุหรือรันแบบ Bound Script จะลองดึง ActiveSpreadsheet)
 */
function getSpreadsheet_() {
  if (SHEET_ID && SHEET_ID !== 'ใส่_ID_ของ_Google_Sheet_ที่นี่') {
    return SpreadsheetApp.openById(SHEET_ID);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    return active;
  }
  throw new Error('กรุณากำหนดค่า SHEET_ID ในไฟล์ Code.js ก่อนใช้งาน หรือผูกสคริปต์กับ Google Sheet');
}

/**
 * สร้างโครงสร้างฐานข้อมูล Google Sheets อัตโนมัติหากยังไม่มี
 * ประกอบด้วยชีต Exams, Results และ Students พร้อมจัดรูปแบบหัวตารางโทนแดง-เหลือง
 */
function setupDatabase() {
  try {
    const ss = getSpreadsheet_();
    const createdSheets = [];

    const specs = [
      { name: SHEET_EXAMS, headers: HEADERS_EXAMS },
      { name: SHEET_RESULTS, headers: HEADERS_RESULTS },
      { name: SHEET_STUDENTS, headers: HEADERS_STUDENTS }
    ];

    specs.forEach(function(spec) {
      let sheet = ss.getSheetByName(spec.name);
      if (!sheet) {
        sheet = ss.insertSheet(spec.name);
        createdSheets.push(spec.name);
      }

      // ตรวจสอบแถวหัวตาราง ถ้ายังว่างให้เขียนหัวคอลัมน์และจัดสไตล์
      const lastCol = Math.max(sheet.getLastColumn(), spec.headers.length);
      const firstRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
      const isEmptyHeader = firstRow.every(function(cell) {
        return cell === '' || cell === null;
      });

      if (isEmptyHeader) {
        const headerRange = sheet.getRange(1, 1, 1, spec.headers.length);
        headerRange.setValues([spec.headers]);
        headerRange
          .setBackground('#991B1B')
          .setFontColor('#FEF08A')
          .setFontWeight('bold')
          .setHorizontalAlignment('center');
        sheet.setFrozenRows(1);
      } else {
        // กรณีชีตเดิมมีอยู่แล้วแต่ยังไม่มีคอลัมน์เสริมท้ายตาราง ให้เพิ่มต่อท้ายอัตโนมัติ
        const existingHeaders = firstRow.map(function(h) { return String(h).trim(); });
        spec.headers.forEach(function(h) {
          if (existingHeaders.indexOf(h) === -1) {
            const newColIdx = sheet.getLastColumn() + 1;
            const cell = sheet.getRange(1, newColIdx);
            cell.setValue(h)
              .setBackground('#991B1B')
              .setFontColor('#FEF08A')
              .setFontWeight('bold')
              .setHorizontalAlignment('center');
          }
        });
      }
    });

    return {
      success: true,
      message: createdSheets.length > 0
        ? 'สร้างฐานข้อมูลสำเร็จ: ' + createdSheets.join(', ')
        : 'ฐานข้อมูลพร้อมใช้งานครบถ้วนแล้ว',
      createdSheets: createdSheets
    };
  } catch (err) {
    return {
      success: false,
      error: 'ไม่สามารถตั้งค่าฐานข้อมูลได้: ' + err.message
    };
  }
}

/**
 * ดึงข้อมูลเริ่มต้นทั้งหมดเมื่อเปิดหน้าเว็บ (ชุดข้อสอบ, รายชื่อนักเรียน, โลโก้)
 */
function getInitialData() {
  try {
    const dbStatus = setupDatabase();
    if (!dbStatus.success) {
      return {
        success: false,
        error: dbStatus.error,
        logoDataUrl: getLogoDataUrl_(),
        exams: [],
        students: []
      };
    }

    const exams = getAllExams_();
    const students = getAllStudents_();
    const logoDataUrl = getLogoDataUrl_();

    return {
      success: true,
      exams: exams,
      students: students,
      logoDataUrl: logoDataUrl,
      configStatus: {
        hasSheetId: SHEET_ID !== 'ใส่_ID_ของ_Google_Sheet_ที่นี่',
        hasLogoId: LOGO_ID !== 'ใส่_ID_ของ_รูปโลโก้ใน_Drive_ที่นี่',
        hasFolderId: FOLDER_ID !== 'ใส่_ID_ของ_โฟลเดอร์เก็บไฟล์_ที่นี่'
      }
    };
  } catch (err) {
    return {
      success: false,
      error: 'เกิดข้อผิดพลาดในการโหลดข้อมูลเริ่มต้น: ' + err.message,
      logoDataUrl: getDefaultLogoSvg_(),
      exams: [],
      students: []
    };
  }
}

/**
 * ดึงรูปโลโก้จาก Google Drive แปลงเป็น Base64 Data URL เพื่อใช้ทั้งบนเว็บและบนกระดาษคำตอบ (ไม่ติดปัญหา CORS)
 */
function getLogoDataUrl_() {
  try {
    if (!LOGO_ID || LOGO_ID === 'ใส่_ID_ของ_รูปโลโก้ใน_Drive_ที่นี่') {
      return getDefaultLogoSvg_();
    }
    const file = DriveApp.getFileById(LOGO_ID);
    const blob = file.getBlob();
    const contentType = blob.getContentType() || 'image/png';
    const base64 = Utilities.base64Encode(blob.getBytes());
    return 'data:' + contentType + ';base64,' + base64;
  } catch (err) {
    return getDefaultLogoSvg_();
  }
}

/**
 * โลโก้สำรองแบบ SVG (ตราอักษรวิชาการโทนแดง-เหลือง) กรณียังไม่ได้ตั้งค่า LOGO_ID
 */
function getDefaultLogoSvg_() {
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120">' +
    '<circle cx="60" cy="60" r="56" fill="#991B1B" stroke="#FACC15" stroke-width="6"/>' +
    '<circle cx="60" cy="60" r="44" fill="none" stroke="#FEF08A" stroke-width="2" stroke-dasharray="4 3"/>' +
    '<text x="60" y="56" text-anchor="middle" fill="#FFFFFF" font-family="sans-serif" font-size="24" font-weight="bold">OMR</text>' +
    '<text x="60" y="78" text-anchor="middle" fill="#FDE047" font-family="sans-serif" font-size="13" font-weight="bold">ACADEMIC</text>' +
    '</svg>';
  return 'data:image/svg+xml;base64,' + Utilities.base64Encode(svg, Utilities.Charset.UTF_8);
}

// ==================== จัดการชุดข้อสอบ (Exams CRUD) ====================

/**
 * อ่านชุดข้อสอบทั้งหมดจากชีต Exams
 */
function getAllExams_() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_EXAMS);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(function(h) { return String(h).trim(); });
  const exams = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    const obj = {};
    headers.forEach(function(h, idx) {
      obj[h] = row[idx];
    });

    let answerKey = {};
    let questionMeta = {};
    try {
      answerKey = obj.AnswerKeyJSON ? JSON.parse(obj.AnswerKeyJSON) : {};
    } catch (e) {
      answerKey = {};
    }
    try {
      questionMeta = obj.QuestionMetaJSON ? JSON.parse(obj.QuestionMetaJSON) : {};
    } catch (e) {
      questionMeta = {};
    }

    exams.push({
      examId: String(obj.ExamID || ''),
      title: String(obj.Title || ''),
      subject: String(obj.Subject || ''),
      totalQuestions: Number(obj.TotalQuestions) || 20,
      choicesPerQuestion: Number(obj.ChoicesPerQuestion) || 4,
      answerKey: answerKey,
      scorePerItem: Number(obj.ScorePerItem) || 1,
      createdAt: obj.CreatedAt ? formatDateTime_(obj.CreatedAt) : '',
      choiceStyle: String(obj.ChoiceStyle || 'TH'),
      questionMeta: questionMeta
    });
  }

  exams.reverse();
  return exams;
}

/**
 * บันทึกหรืออัปเดตชุดข้อสอบลงในชีต Exams
 */
function saveExam(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    setupDatabase();

    if (!payload || !payload.title) {
      throw new Error('กรุณาระบุชื่อชุดข้อสอบ');
    }

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_EXAMS);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
      .map(function(h) { return String(h).trim(); });

    const examId = payload.examId && String(payload.examId).trim() !== ''
      ? String(payload.examId).trim()
      : generateExamId_();

    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    const recordMap = {
      ExamID: examId,
      Title: String(payload.title || '').trim(),
      Subject: String(payload.subject || '').trim(),
      TotalQuestions: Number(payload.totalQuestions) || 20,
      ChoicesPerQuestion: Number(payload.choicesPerQuestion) || 4,
      AnswerKeyJSON: JSON.stringify(payload.answerKey || {}),
      ScorePerItem: Number(payload.scorePerItem) || 1,
      CreatedAt: payload.createdAt || nowStr,
      ChoiceStyle: String(payload.choiceStyle || 'TH'),
      QuestionMetaJSON: JSON.stringify(payload.questionMeta || {})
    };

    const rowValues = headers.map(function(h) {
      return recordMap.hasOwnProperty(h) ? recordMap[h] : '';
    });

    const lastRow = sheet.getLastRow();
    let existingRowIndex = -1;
    if (lastRow >= 2) {
      const idValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < idValues.length; i++) {
        if (String(idValues[i][0]).trim() === examId) {
          existingRowIndex = i + 2;
          break;
        }
      }
    }

    if (existingRowIndex !== -1) {
      sheet.getRange(existingRowIndex, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    return {
      success: true,
      examId: examId,
      message: existingRowIndex !== -1 ? 'อัปเดตชุดข้อสอบเรียบร้อยแล้ว' : 'บันทึกชุดข้อสอบใหม่เรียบร้อยแล้ว',
      exams: getAllExams_()
    };
  } catch (err) {
    return {
      success: false,
      error: 'ไม่สามารถบันทึกชุดข้อสอบได้: ' + err.message
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบชุดข้อสอบตาม ExamID
 */
function deleteExam(examId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    if (!examId) throw new Error('ไม่พบรหัสชุดข้อสอบ');

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_EXAMS);
    const lastRow = sheet.getLastRow();
    let deleted = false;

    if (lastRow >= 2) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]).trim() === String(examId).trim()) {
          sheet.deleteRow(i + 2);
          deleted = true;
          break;
        }
      }
    }

    if (!deleted) {
      throw new Error('ไม่พบชุดข้อสอบรหัส ' + examId);
    }

    return {
      success: true,
      message: 'ลบชุดข้อสอบเรียบร้อยแล้ว',
      exams: getAllExams_()
    };
  } catch (err) {
    return {
      success: false,
      error: 'ไม่สามารถลบชุดข้อสอบได้: ' + err.message
    };
  } finally {
    lock.releaseLock();
  }
}

// ==================== จัดการผลคะแนน (Results CRUD) ====================

/**
 * ดึงผลคะแนนทั้งหมดของชุดข้อสอบที่เลือก
 */
function getExamResults(examId) {
  try {
    setupDatabase();
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_RESULTS);
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: true, results: [] };
    }

    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(function(h) { return String(h).trim(); });
    const results = [];

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue;
      const obj = {};
      headers.forEach(function(h, idx) {
        obj[h] = row[idx];
      });

      if (examId && String(obj.ExamID).trim() !== String(examId).trim()) {
        continue;
      }

      let studentAnswers = {};
      try {
        studentAnswers = obj.StudentAnswersJSON ? JSON.parse(obj.StudentAnswersJSON) : {};
      } catch (e) {
        studentAnswers = {};
      }

      results.push({
        scanId: String(obj.ScanID || ''),
        examId: String(obj.ExamID || ''),
        studentId: String(obj.StudentID || ''),
        studentName: String(obj.StudentName || ''),
        score: Number(obj.Score) || 0,
        totalScore: Number(obj.TotalScore) || 0,
        studentAnswers: studentAnswers,
        scannedAt: obj.ScannedAt ? formatDateTime_(obj.ScannedAt) : ''
      });
    }

    results.reverse();
    return { success: true, results: results };
  } catch (err) {
    return {
      success: false,
      error: 'ไม่สามารถดึงผลคะแนนได้: ' + err.message,
      results: []
    };
  }
}

/**
 * บันทึกผลการสแกนตรวจข้อสอบ (พร้อมตรวจสอบการสแกนซ้ำ และดึงชื่อนักเรียนอัตโนมัติจากชีต Students)
 */
function saveScanResult(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    setupDatabase();

    if (!payload || !payload.examId) {
      throw new Error('ไม่พบรหัสชุดข้อสอบ (ExamID)');
    }

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_RESULTS);
    const studentId = String(payload.studentId || '').trim() || '00000';
    let studentName = String(payload.studentName || '').trim();

    if (!studentName) {
      const students = getAllStudents_();
      const found = students.find(function(s) {
        return String(s.studentId).trim() === studentId;
      });
      if (found) {
        studentName = found.studentName;
      } else {
        studentName = 'นักเรียนรหัส ' + studentId;
      }
    }

    const lastRow = sheet.getLastRow();
    let duplicateRowIndex = -1;
    if (lastRow >= 2 && studentId !== '00000') {
      const existingData = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
      for (let i = 0; i < existingData.length; i++) {
        if (
          String(existingData[i][1]).trim() === String(payload.examId).trim() &&
          String(existingData[i][2]).trim() === studentId
        ) {
          duplicateRowIndex = i + 2;
          break;
        }
      }
    }

    if (duplicateRowIndex !== -1 && !payload.overwriteDuplicate) {
      return {
        success: false,
        isDuplicate: true,
        error: 'พบข้อมูลการสแกนของรหัสนักเรียน ' + studentId + ' ในชุดข้อสอบนี้แล้ว ต้องการบันทึกทับหรือไม่?'
      };
    }

    const scanId = payload.scanId || ('SCN-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900));
    const scannedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');

    const rowData = [
      scanId,
      String(payload.examId).trim(),
      studentId,
      studentName,
      Number(payload.score) || 0,
      Number(payload.totalScore) || 0,
      JSON.stringify(payload.studentAnswers || {}),
      scannedAt
    ];

    if (duplicateRowIndex !== -1 && payload.overwriteDuplicate) {
      sheet.getRange(duplicateRowIndex, 1, 1, rowData.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }

    return {
      success: true,
      scanId: scanId,
      studentName: studentName,
      message: duplicateRowIndex !== -1
        ? 'อัปเดตคะแนนทับข้อมูลเดิมเรียบร้อยแล้ว'
        : 'บันทึกคะแนนเรียบร้อยแล้ว'
    };
  } catch (err) {
    return {
      success: false,
      error: 'ไม่สามารถบันทึกผลคะแนนได้: ' + err.message
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบรายการผลคะแนนตาม ScanID
 */
function deleteScanResult(scanId) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    if (!scanId) throw new Error('ไม่พบรหัสการสแกน (ScanID)');

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_RESULTS);
    const lastRow = sheet.getLastRow();
    let deleted = false;

    if (lastRow >= 2) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]).trim() === String(scanId).trim()) {
          sheet.deleteRow(i + 2);
          deleted = true;
          break;
        }
      }
    }

    if (!deleted) {
      throw new Error('ไม่พบข้อมูลการสแกนรหัส ' + scanId);
    }

    return { success: true, message: 'ลบรายการผลคะแนนเรียบร้อยแล้ว' };
  } catch (err) {
    return { success: false, error: 'ไม่สามารถลบรายการได้: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

// ==================== จัดการรายชื่อนักเรียน (Students) ====================

function getAllStudents_() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_STUDENTS);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getDataRange().getValues();
  const students = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    students.push({
      studentId: String(row[0]).trim(),
      studentName: String(row[1] || '').trim(),
      classroom: String(row[2] || '').trim(),
      seatNumber: String(row[3] || '').trim()
    });
  }
  return students;
}

function saveStudentsBulk(studentsArray) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    setupDatabase();

    if (!Array.isArray(studentsArray) || studentsArray.length === 0) {
      throw new Error('ไม่มีข้อมูลรายชื่อนักเรียนที่จะบันทึก');
    }

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_STUDENTS);
    const existing = getAllStudents_();
    const map = {};

    existing.forEach(function(s) {
      map[s.studentId] = s;
    });

    studentsArray.forEach(function(s) {
      const id = String(s.studentId || '').trim();
      if (!id) return;
      map[id] = {
        studentId: id,
        studentName: String(s.studentName || '').trim(),
        classroom: String(s.classroom || '').trim(),
        seatNumber: String(s.seatNumber || '').trim()
      };
    });

    const rows = Object.keys(map).map(function(id) {
      const s = map[id];
      return [s.studentId, s.studentName, s.classroom, s.seatNumber];
    });

    if (sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).clearContent();
    }
    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, 4).setValues(rows);
    }

    return {
      success: true,
      message: 'บันทึกรายชื่อนักเรียนทั้งหมด ' + rows.length + ' คนเรียบร้อยแล้ว',
      students: getAllStudents_()
    };
  } catch (err) {
    return {
      success: false,
      error: 'ไม่สามารถบันทึกรายชื่อนักเรียนได้: ' + err.message
    };
  } finally {
    lock.releaseLock();
  }
}

// ==================== Google Drive OCR API (สำหรับไฟล์ PDF สแกน/รูปภาพ/DOCX) ====================

/**
 * อัปโหลดไฟล์ชั่วคราวไปยัง FOLDER_ID แล้วแปลงด้วย Google Drive OCR API เพื่อดึงข้อความออกมา
 * หมายเหตุ: ต้องเปิดใช้งานบริการเสริม "Drive API" (Services > + > Drive API) ใน Apps Script
 */
function extractTextWithDriveOCR(base64Data, fileName, mimeType) {
  let tempDocId = null;
  try {
    if (!base64Data) {
      throw new Error('ไม่พบข้อมูลไฟล์ที่ส่งเข้ามา');
    }

    const bytes = Utilities.base64Decode(base64Data);
    const blob = Utilities.newBlob(bytes, mimeType || 'application/octet-stream', fileName || 'uploaded_exam');

    let parentFolder = null;
    if (FOLDER_ID && FOLDER_ID !== 'ใส่_ID_ของ_โฟลเดอร์เก็บไฟล์_ที่นี่') {
      try {
        parentFolder = DriveApp.getFolderById(FOLDER_ID);
      } catch (e) {
        parentFolder = null;
      }
    }

    if (typeof Drive === 'undefined' || !Drive.Files) {
      throw new Error(
        'ยังไม่ได้เปิดใช้งาน Drive API ใน Google Apps Script ' +
        '(ไปที่เมนู Services > กด + > เลือก Drive API แล้วกด Add)'
      );
    }

    // รองรับทั้ง Drive API v3 และ v2
    if (typeof Drive.Files.create === 'function') {
      const resourceV3 = {
        name: 'TEMP_OCR_' + Date.now() + '_' + (fileName || 'exam'),
        mimeType: 'application/vnd.google-apps.document'
      };
      if (parentFolder) {
        resourceV3.parents = [parentFolder.getId()];
      }
      const created = Drive.Files.create(resourceV3, blob, {
        ocrLanguage: 'th'
      });
      tempDocId = created.id;
    } else if (typeof Drive.Files.insert === 'function') {
      const resourceV2 = {
        title: 'TEMP_OCR_' + Date.now() + '_' + (fileName || 'exam'),
        mimeType: 'application/vnd.google-apps.document'
      };
      if (parentFolder) {
        resourceV2.parents = [{ id: parentFolder.getId() }];
      }
      const inserted = Drive.Files.insert(resourceV2, blob, {
        ocr: true,
        ocrLanguage: 'th',
        convert: true
      });
      tempDocId = inserted.id;
    } else {
      throw new Error('ไม่พบเมธอดแปลงไฟล์ของ Drive API');
    }

    const doc = DocumentApp.openById(tempDocId);
    const extractedText = doc.getBody().getText();

    try {
      DriveApp.getFileById(tempDocId).setTrashed(true);
    } catch (cleanErr) {}

    return {
      success: true,
      text: extractedText,
      message: 'อ่านข้อความผ่าน Google Drive OCR สำเร็จ'
    };
  } catch (err) {
    if (tempDocId) {
      try { DriveApp.getFileById(tempDocId).setTrashed(true); } catch (e) {}
    }
    return {
      success: false,
      error: 'Google Drive OCR ล้มเหลว: ' + err.message
    };
  }
}

// ==================== ฟังก์ชันเสริม (Utilities) ====================

function generateExamId_() {
  const now = new Date();
  const y = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyMMdd');
  const rand = Math.floor(1000 + Math.random() * 9000);
  return 'EXM-' + y + '-' + rand;
}

function formatDateTime_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  }
  return String(val || '');
}

function escapeHtml_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}