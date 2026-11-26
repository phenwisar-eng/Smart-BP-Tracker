/**
 * ============================================================================
 * ระบบหลังบ้านสำหรับเว็บแอปพลิเคชัน "สมุดบันทึกความดันโลหิต"
 * จัดทำโดย ศูนย์ส่งเสริมฟื้นฟูสุขภาพผู้สูงอายุ
 * 
 * หน้าที่หลัก:
 * 1. เปิดหน้าเว็บแอปพลิเคชัน (Index.html) รองรับมือถือและ PWA
 * 2. สร้างและเชื่อมต่อไฟล์ Google Sheets อัตโนมัติ แยกเป็น 4 แผ่นงาน:
 *    - ผู้ใช้งาน
 *    - บันทึกความดัน
 *    - นัดหมายแพทย์
 *    - รายการยาประจำ
 * 3. ซิงค์ข้อมูลจากผู้ใช้งานทุกเครื่องแบบเรียลไทม์อย่างปลอดภัยด้วย LockService
 * ============================================================================
 */

// ชื่อไฟล์ Google Sheets และชื่อแผ่นงานทั้ง 4 แผ่น
const SPREADSHEET_NAME = 'ฐานข้อมูล_สมุดบันทึกความดันโลหิต_ศูนย์ส่งเสริมฟื้นฟูสุขภาพผู้สูงอายุ';
const SHEET_NAMES = {
  USERS: 'ผู้ใช้งาน',
  BP_LOGS: 'บันทึกความดัน',
  APPOINTMENTS: 'นัดหมายแพทย์',
  MEDICATIONS: 'รายการยาประจำ',
  HEALTH_LINKS: 'สาระสุขภาพ'
};
// คีย์สำหรับเก็บ Spreadsheet ID, รหัสผ่านเจ้าหน้าที่ และ API Key ฝั่งเซิร์ฟเวอร์
const PROP_SHEET_ID = 'BP_TRACKER_SPREADSHEET_ID';
const PROP_GEMINI_KEY = 'GEMINI_API_KEY';
const PROP_ADMIN_PASSCODE = 'ADMIN_PASSCODE';
const DEFAULT_ADMIN_PASSCODE = 'admin1234';
const HEALTH_MEDIA_STAFF_CODE = '0933268914';
/**
 * ฟังก์ชันหลักเมื่อเปิด Web App URL
 * แสดงผลหน้า Index.html พร้อมตั้งค่า Meta Viewport สำหรับ iPhone และ Android
 */
function doGet(e) {
  try {
    const template = HtmlService.createTemplateFromFile('Index');
    return template
      .evaluate()
      .setTitle('สมุดบันทึกความดันโลหิต')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no, viewport-fit=cover')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (error) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;padding:24px;text-align:center;">' +
      '<h2>เกิดข้อผิดพลาดในการโหลดหน้าแอปพลิเคชัน</h2>' +
      '<p>กรุณาตรวจสอบว่ามีไฟล์ชื่อ Index.html อยู่ในโปรเจกต์ Google Apps Script</p>' +
      '<p style="color:#dc2626;">' + error.message + '</p></div>'
    );
  }
}

/**
 * ค้นหาหรือสร้างไฟล์ Google Sheets อัตโนมัติพร้อมโครงสร้าง 4 แผ่นงาน
 * @return {GoogleAppsScript.Spreadsheet.Spreadsheet} ออบเจกต์ Spreadsheet
 */
function getOrCreateSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;

  // 1. ลองเปิดจาก Spreadsheet ID ที่บันทึกไว้ใน Script Properties
  const savedId = props.getProperty(PROP_SHEET_ID);
  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
    } catch (err) {
      // หากไฟล์ถูกลบหรือไม่สามารถเข้าถึงได้ จะดำเนินการตรวจสอบขั้นถัดไป
      ss = null;
    }
  }

  // 2. หากเป็น Container-bound script (ผูกกับชีตอยู่แล้ว) ให้ใช้ชีตปัจจุบัน
  if (!ss) {
    try {
      const activeSs = SpreadsheetApp.getActiveSpreadsheet();
      if (activeSs) {
        ss = activeSs;
        props.setProperty(PROP_SHEET_ID, ss.getId());
      }
    } catch (err) {
      ss = null;
    }
  }

  // 3. หากยังไม่มี ให้สร้างไฟล์ Google Sheets ใหม่โดยอัตโนมัติ
  if (!ss) {
    ss = SpreadsheetApp.create(SPREADSHEET_NAME);
    props.setProperty(PROP_SHEET_ID, ss.getId());
  }

  // ตรวจสอบและสร้างแผ่นงานทั้ง 4 แผ่นพร้อมหัวตาราง
  ensureSheetStructure_(ss);
  return ss;
}

/**
 * ตรวจสอบและสร้างแผ่นงานทั้ง 4 แผ่นพร้อมตกแต่งหัวตารางให้เรียบร้อย
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function ensureSheetStructure_(ss) {
  const schemas = [
    {
      name: SHEET_NAMES.USERS,
      headers: [
        'รหัสเครื่อง (User ID)',
        'ชื่อ-นามสกุล',
        'เพศ',
        'อายุ (ปี)',
        'โรคประจำตัว',
        'อัปเดตล่าสุด'
      ]
    },
    {
      name: SHEET_NAMES.BP_LOGS,
      headers: [
        'รหัสเครื่อง (User ID)',
        'ชื่อผู้ใช้งาน',
        'รหัสรายการ',
        'วันที่วัด',
        'เวลาที่วัด',
        'ตัวบน (SYS)',
        'ตัวล่าง (DIA)',
        'ชีพจร (PULSE)',
        'ระดับความดัน',
        'บันทึกเพิ่มเติม/ช่วงเวลา',
        'แนบรูปภาพ',
        'เวลาซิงค์ข้อมูล'
      ]
    },
    {
      name: SHEET_NAMES.APPOINTMENTS,
      headers: [
        'รหัสเครื่อง (User ID)',
        'ชื่อผู้ใช้งาน',
        'รหัสนัดหมาย',
        'วันที่นัด',
        'เวลานัด',
        'สถานที่นัด',
        'ชื่อแพทย์',
        'สิ่งที่ต้องเตรียมตัว',
        'แจ้งเตือนล่วงหน้า (วัน)',
        'แนบรูปใบนัด',
        'เวลาซิงค์ข้อมูล'
      ]
    },
    {
      name: SHEET_NAMES.MEDICATIONS,
      headers: [
        'รหัสเครื่อง (User ID)',
        'ชื่อผู้ใช้งาน',
        'รหัสยา',
        'ชื่อยา',
        'วิธีรับประทาน',
        'รายละเอียดเพิ่มเติม',
        'แนบรูปยา/ซองยา',
        'เวลาซิงค์ข้อมูล'
      ]
    },
    {
      name: SHEET_NAMES.HEALTH_LINKS,
      headers: [
        'รหัสสื่อ',
        'หัวข้อสื่อความรู้',
        'หมวดหมู่',
        'ลิงก์ (URL)',
        'คำอธิบายเพิ่มเติม',
        'อัปเดตล่าสุด'
      ]
    }
  ];

  schemas.forEach(function(schema) {
    let sheet = ss.getSheetByName(schema.name);
    if (!sheet) {
      sheet = ss.insertSheet(schema.name);
    }

    // สร้างหัวตารางหากแผ่นงานยังว่างอยู่
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(schema.headers);
      const headerRange = sheet.getRange(1, 1, 1, schema.headers.length);
      headerRange
        .setBackground('#0d9488')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle');
      sheet.setFrozenRows(1);
      sheet.setRowHeight(1, 34);
    }
  });

  // ลบแผ่นงานเริ่มต้น (Sheet1 / แผ่น1) หากว่างเปล่าและมีแผ่นงานหลักครบแล้ว
  const defaultSheetNames = ['Sheet1', 'แผ่น1'];
  defaultSheetNames.forEach(function(defName) {
    const defSheet = ss.getSheetByName(defName);
    if (defSheet && ss.getSheets().length > 5 && defSheet.getLastRow() === 0) {
      try {
        ss.deleteSheet(defSheet);
      } catch (e) {
        // ข้ามหากไม่สามารถลบได้
      }
    }
  });
}

/**
 * แปลค่าระดับความดันโลหิตเป็นข้อความภาษาไทย
 */
function classifyBloodPressure_(sys, dia) {
  const s = Number(sys) || 0;
  const d = Number(dia) || 0;
  if (s >= 140 || d >= 90) {
    return 'ความดันสูง';
  }
  if (s >= 130 || d >= 85) {
    return 'สูงเล็กน้อย';
  }
  return 'ปกติ';
}

/**
 * แปลรหัสเพศเป็นภาษาไทยสำหรับจัดเก็บใน Google Sheets
 */
function translateGender_(gender) {
  if (gender === 'male') return 'ชาย';
  if (gender === 'female') return 'หญิง';
  return 'ไม่ระบุ';
}

/**
 * อัปเดตข้อมูลเฉพาะแถวของผู้ใช้งาน (userId) ในแผ่นงานที่กำหนด
 * ช่วยให้ผู้ใช้งานหลายคนซิงค์ข้อมูลพร้อมกันได้โดยไม่ลบข้อมูลของผู้อื่น
 */
function replaceUserRows_(sheet, userId, newRows) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  let keptRows = [];
  if (lastRow > 1) {
    const allData = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    keptRows = allData.filter(function(row) {
      return String(row[0]) !== String(userId);
    });
  }

  const combinedRows = keptRows.concat(newRows);

  // ล้างข้อมูลเดิมใต้หัวตาราง
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  }

  // เขียนข้อมูลชุดใหม่ทั้งหมดลงในครั้งเดียว (Batch Write เพื่อความรวดเร็ว)
  if (combinedRows.length > 0) {
    sheet.getRange(2, 1, combinedRows.length, combinedRows[0].length).setValues(combinedRows);
  }
}

/**
 * ฟังก์ชันหลักที่ถูกเรียกจากหน้าเว็บ (Index.html) ผ่าน google.script.run
 * เพื่อซิงค์ข้อมูลทั้งหมดของผู้ใช้งานลง Google Sheets 4 แผ่นงานแบบเรียลไทม์
 * 
 * @param {Object} payload ข้อมูลทั้งหมดจากฝั่งผู้ใช้งาน { userId, profile, bpRecords, appointments, medications }
 * @return {Object} ผลลัพธ์การซิงค์พร้อมเวลาและลิงก์ไฟล์ Google Sheets
 */
function syncAllUserData(payload) {
  const lock = LockService.getScriptLock();
  try {
    // รอคิวสูงสุด 20 วินาทีเพื่อป้องกันข้อมูลชนกันกรณีมีผู้ใช้ซิงค์พร้อมกันหลายเครื่อง
    lock.waitLock(20000);

    if (!payload || !payload.userId) {
      throw new Error('ไม่พบรหัสผู้ใช้งาน (userId) สำหรับการซิงค์ข้อมูล');
    }

    const ss = getOrCreateSpreadsheet_();
    const tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
    const syncTimestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    const userId = String(payload.userId);
    const profile = payload.profile || {};
    const userName = profile.name ? String(profile.name).trim() : 'ไม่ระบุชื่อ';
    const bpRecords = Array.isArray(payload.bpRecords) ? payload.bpRecords : [];
    const appointments = Array.isArray(payload.appointments) ? payload.appointments : [];
    const medications = Array.isArray(payload.medications) ? payload.medications : [];

    // 1. ซิงค์แผ่นงาน "ผู้ใช้งาน"
    const userSheet = ss.getSheetByName(SHEET_NAMES.USERS);
    const userRows = [[
      userId,
      userName,
      translateGender_(profile.gender),
      profile.age !== '' && profile.age !== undefined && profile.age !== null ? Number(profile.age) : '',
      profile.disease || 'โรคความดันโลหิตสูง',
      syncTimestamp
    ]];
    replaceUserRows_(userSheet, userId, userRows);

    // 2. ซิงค์แผ่นงาน "บันทึกความดัน"
    const bpSheet = ss.getSheetByName(SHEET_NAMES.BP_LOGS);
    const bpRows = bpRecords.map(function(item) {
      const tagsText = Array.isArray(item.tags) && item.tags.length > 0 ? item.tags.join(', ') : '';
      const combinedNote = [tagsText, item.note || ''].filter(Boolean).join(' | ');
      return [
        userId,
        userName,
        String(item.id || ''),
        String(item.date || ''),
        String(item.time || ''),
        Number(item.sys) || 0,
        Number(item.dia) || 0,
        Number(item.pulse) || 0,
        classifyBloodPressure_(item.sys, item.dia),
        combinedNote,
        item.image ? 'มีรูปภาพ (เก็บในเครื่อง)' : 'ไม่มี',
        syncTimestamp
      ];
    });
    replaceUserRows_(bpSheet, userId, bpRows);

    // 3. ซิงค์แผ่นงาน "นัดหมายแพทย์"
    const apptSheet = ss.getSheetByName(SHEET_NAMES.APPOINTMENTS);
    const apptRows = appointments.map(function(item) {
      return [
        userId,
        userName,
        String(item.id || ''),
        String(item.date || ''),
        String(item.time || ''),
        String(item.location || 'ศูนย์ส่งเสริมฟื้นฟูสุขภาพผู้สูงอายุ'),
        String(item.doctor || ''),
        String(item.preparation || ''),
        Number(item.remindDays) || 1,
        item.image ? 'มีรูปใบนัด (เก็บในเครื่อง)' : 'ไม่มี',
        syncTimestamp
      ];
    });
    replaceUserRows_(apptSheet, userId, apptRows);

    // 4. ซิงค์แผ่นงาน "รายการยาประจำ"
    const medSheet = ss.getSheetByName(SHEET_NAMES.MEDICATIONS);
    const medRows = medications.map(function(item) {
      return [
        userId,
        userName,
        String(item.id || ''),
        String(item.name || ''),
        String(item.dosage || ''),
        String(item.note || ''),
        item.image ? 'มีรูปซองยา/เม็ดยา (เก็บในเครื่อง)' : 'ไม่มี',
        syncTimestamp
      ];
    });
    replaceUserRows_(medSheet, userId, medRows);

    return {
      success: true,
      syncedAt: syncTimestamp,
      spreadsheetUrl: ss.getUrl(),
      counts: {
        bpRecords: bpRows.length,
        appointments: apptRows.length,
        medications: medRows.length
      }
    };
  } catch (error) {
    return {
      success: false,
      error: error.message || 'เกิดข้อผิดพลาดในการซิงค์ข้อมูลลง Google Sheets'
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {
      // ไม่ต้องดำเนินการหากไม่ได้ถือล็อก
    }
  }
}

/**
 * ฟังก์ชันเสริม (ทางเลือก): สำหรับแอดมินเรียกใช้หนึ่งครั้งเพื่อสร้างชีตล่วงหน้าและดู URL
 */
function setupDatabaseManually() {
  const ss = getOrCreateSpreadsheet_();
  Logger.log('สร้าง/เชื่อมต่อฐานข้อมูลสำเร็จ: ' + ss.getUrl());
  return ss.getUrl();
}

/**
 * ฟังก์ชันเสริม (ทางเลือก): ดึง Gemini API Key จาก Script Properties หากตั้งค่าไว้ฝั่งเซิร์ฟเวอร์
 */
function getServerGeminiKey() {
  try {
    return PropertiesService.getScriptProperties().getProperty(PROP_GEMINI_KEY) || '';
  } catch (e) {
    return '';
  }
}

/**
 * ============================================================================
 * ส่วนจัดการสาระสุขภาพส่วนกลาง และระบบผู้ดูแล (Admin API)
 * ============================================================================
 */

function getAdminPasscode_() {
  const saved = PropertiesService.getScriptProperties().getProperty(PROP_ADMIN_PASSCODE);
  return saved ? String(saved) : DEFAULT_ADMIN_PASSCODE;
}

function isValidAdmin_(passcode) {
  return String(passcode || '') === getAdminPasscode_();
}

/**
 * ตรวจสอบรหัสผ่านเจ้าหน้าที่เมื่อกดเข้าหน้า Admin
 */
function verifyAdminLogin(passcode) {
  return { success: isValidAdmin_(passcode) };
}

/**
 * ตรวจสอบรหัสเจ้าหน้าที่ก่อนเพิ่มสื่อความรู้สุขภาพทุกครั้ง (0933268914)
 */
function verifyHealthMediaCode(code) {
  return { success: String(code || '').trim() === HEALTH_MEDIA_STAFF_CODE };
}

/**
 * ดึงรายการสาระสุขภาพส่วนกลาง (ผู้ป่วยทุกคนเปิดดูได้)
 */
function getPublicHealthLinks() {
  try {
    const ss = getOrCreateSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_NAMES.HEALTH_LINKS);
    if (!sheet || sheet.getLastRow() <= 1) {
      return [];
    }
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
    return rows
      .filter(function(r) { return r[0] && r[1] && r[3]; })
      .map(function(r) {
        return {
          id: String(r[0]),
          title: String(r[1]),
          category: String(r[2]) === 'คลิปวิดีโอ' ? 'คลิปวิดีโอ' : 'ความรู้สุขภาพ',
          url: String(r[3]),
          description: String(r[4] || ''),
          updatedAt: String(r[5] || '')
        };
      })
      .reverse();
  } catch (err) {
    return [];
  }
}

/**
 * เพิ่มหรือแก้ไขสื่อความรู้สุขภาพ (เฉพาะเจ้าหน้าที่ที่ยืนยันรหัสแล้ว)
 */
function adminSaveHealthLink(passcode, item) {
  const isStaffMediaCode = String(passcode || '').trim() === HEALTH_MEDIA_STAFF_CODE;
  const isAdmin = isValidAdmin_(passcode);

  if (!isStaffMediaCode && !isAdmin) {
    return { success: false, error: 'ไม่มีสิทธิ์เข้าถึงระบบผู้ดูแล' };
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = getOrCreateSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_NAMES.HEALTH_LINKS);
    const tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
    const nowStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    const itemId = String(item.id || ('HLTH_' + Date.now()));
    const category = String(item.category) === 'คลิปวิดีโอ' ? 'คลิปวิดีโอ' : 'ความรู้สุขภาพ';
    const rowData = [
      itemId,
      String(item.title || '').trim(),
      category,
      String(item.url || '').trim(),
      String(item.description || '').trim(),
      nowStr
    ];

    const lastRow = sheet.getLastRow();
    let updated = false;
    if (lastRow > 1) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === itemId) {
          sheet.getRange(i + 2, 1, 1, 6).setValues([rowData]);
          updated = true;
          break;
        }
      }
    }

    if (!updated) {
      // กรณีเพิ่มสื่อความรู้รายการใหม่ ต้องยืนยันด้วยรหัสเจ้าหน้าที่ 0933268914 เท่านั้น
      if (!isStaffMediaCode) {
        return { success: false, error: 'กรุณากรอกรหัสเจ้าหน้าที่ให้ถูกต้องก่อนเพิ่มสื่อความรู้' };
      }
      sheet.appendRow(rowData);
    }

    return {
      success: true,
      items: getPublicHealthLinks()
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * ลบสื่อความรู้สุขภาพ (เฉพาะ Admin)
 */
function adminDeleteHealthLink(passcode, itemId) {
  if (!isValidAdmin_(passcode)) {
    return { success: false, error: 'ไม่มีสิทธิ์เข้าถึงระบบผู้ดูแล' };
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ss = getOrCreateSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_NAMES.HEALTH_LINKS);
    const lastRow = sheet.getLastRow();

    if (lastRow > 1) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === String(itemId)) {
          sheet.deleteRow(i + 2);
          break;
        }
      }
    }

    return {
      success: true,
      items: getPublicHealthLinks()
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/**
 * ดึงข้อมูลภาพรวมทั้งหมดสำหรับหน้า Admin Dashboard
 */
function adminGetDashboardData(passcode) {
  if (!isValidAdmin_(passcode)) {
    return { success: false, error: 'ไม่มีสิทธิ์เข้าถึงระบบผู้ดูแล' };
  }
  try {
    const ss = getOrCreateSpreadsheet_();
    const userSheet = ss.getSheetByName(SHEET_NAMES.USERS);
    const bpSheet = ss.getSheetByName(SHEET_NAMES.BP_LOGS);
    const healthLinks = getPublicHealthLinks();

    const userRows = (userSheet && userSheet.getLastRow() > 1)
      ? userSheet.getRange(2, 1, userSheet.getLastRow() - 1, 6).getValues()
      : [];
    const bpRows = (bpSheet && bpSheet.getLastRow() > 1)
      ? bpSheet.getRange(2, 1, bpSheet.getLastRow() - 1, 12).getValues()
      : [];

    // สรุปบันทึกความดันล่าสุดของผู้ป่วยแต่ละคน
    const bpMap = {};
    bpRows.forEach(function(r) {
      const uid = String(r[0] || '');
      if (!uid) return;
      if (!bpMap[uid]) {
        bpMap[uid] = { count: 0, latestKey: '', latestBp: '-', latestStatus: '-', latestDate: '-' };
      }
      bpMap[uid].count += 1;
      const dtKey = String(r[3] || '') + 'T' + String(r[4] || '00:00');
      if (dtKey >= bpMap[uid].latestKey) {
        bpMap[uid].latestKey = dtKey;
        bpMap[uid].latestBp = r[5] + '/' + r[6] + ' (ชีพจร ' + r[7] + ')';
        bpMap[uid].latestStatus = String(r[8] || '-');
        bpMap[uid].latestDate = String(r[3] || '') + ' ' + String(r[4] || '');
      }
    });

    const patients = userRows.map(function(u) {
      const uid = String(u[0] || '');
      const bpInfo = bpMap[uid] || { count: 0, latestBp: 'ยังไม่มีบันทึก', latestStatus: '-', latestDate: '-' };
      return {
        userId: uid,
        name: String(u[1] || 'ไม่ระบุชื่อ'),
        gender: String(u[2] || 'ไม่ระบุ'),
        age: u[3] !== '' ? String(u[3]) : '-',
        disease: String(u[4] || 'โรคความดันโลหิตสูง'),
        bpCount: bpInfo.count,
        latestBp: bpInfo.latestBp,
        latestStatus: bpInfo.latestStatus,
        latestDate: bpInfo.latestDate
      };
    });

    const hasOcrKey = Boolean(PropertiesService.getScriptProperties().getProperty(PROP_GEMINI_KEY));

    return {
      success: true,
      spreadsheetUrl: ss.getUrl(),
      hasOcrKey: hasOcrKey,
      stats: {
        users: patients.length,
        bpRecords: bpRows.length,
        healthLinks: healthLinks.length
      },
      patients: patients,
      healthLinks: healthLinks
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * บันทึกการตั้งค่าระบบจากหน้า Admin (API Key สำหรับระบบอ่านภาพ และ/หรือ เปลี่ยนรหัสผ่าน Admin)
 */
function adminUpdateSettings(passcode, settings) {
  if (!isValidAdmin_(passcode)) {
    return { success: false, error: 'ไม่มีสิทธิ์เข้าถึงระบบผู้ดูแล' };
  }
  try {
    const props = PropertiesService.getScriptProperties();
    if (settings && settings.ocrApiKey) {
      props.setProperty(PROP_GEMINI_KEY, String(settings.ocrApiKey).trim());
    }
    if (settings && settings.newPasscode && String(settings.newPasscode).trim().length >= 4) {
      props.setProperty(PROP_ADMIN_PASSCODE, String(settings.newPasscode).trim());
    }
    return { success: true };
  } catch (err) {
    return { success: false, error: err.message };
  }
}