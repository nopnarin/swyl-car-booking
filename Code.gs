/**
 * ============================================================================
 * ระบบขอใช้รถส่วนกลาง (Vehicle Booking System) - Google Apps Script Backend
 * โรงเรียนเฉลิมพระเกียรติสมเด็จพระศรีนครินทร์ ยะลา
 * ฐานข้อมูล: Google Sheets (SpreadsheetApp)
 * ============================================================================
 */

const SHEET_NAMES = {
  BOOKINGS: 'Bookings',
  DRIVERS: 'Drivers',
  DRIVER_RATINGS: 'DriverRatings',
  POSITION_VEHICLES: 'PositionVehicles',
  CENTRAL_VEHICLES: 'CentralVehicles',
  MAINTENANCE_LOGS: 'MaintenanceLogs',
  SETTINGS: 'Settings',
};

const DEFAULT_ADMIN_EMAIL = 'nopnarin@swyl.ac.th';
const DEFAULT_ADMIN_PIN = 'swyl2569'; // สามารถเปลี่ยนได้ในชีต Settings
const DEFAULT_TYPE3_PDF_FOLDER_ID = '1ssn8dJ3x4aKJZ_Owrj2JOAFr3uekyt2o';

const HEADERS = {
  Bookings: [
    'id', 'requester', 'requesterPos', 'vehicles', 'purpose',
    'origin', 'destination', 'start', 'end', 'contact',
    'passengers', 'timestamp', 'userId', 'userEmail', 'status',
    'driverId', 'driverName', 'licensePlate', 'startMile', 'endMile',
    'distance', 'rating', 'review', 'reviewAt', 'updatedAt', 'ratingTags',
    'type3PdfFileId', 'type3PdfUrl', 'type3PdfUpdatedAt'
  ],
  Drivers: [
    'id', 'name', 'phone', 'photo', 'isBackup',
    'order', 'vehicles', 'rating', 'ratingCount'
  ],
  DriverRatings: [
    'id', 'driverId', 'userId', 'score', 'timestamp',
    'bookingId', 'tags', 'comment', 'raterName'
  ],
  PositionVehicles: [
    'id', 'name', 'model', 'plate', 'position',
    'price', 'purchasedDate', 'soldDate', 'note'
  ],
  CentralVehicles: [
    'id', 'name', 'model', 'plate', 'department',
    'price', 'purchasedDate', 'soldDate', 'note'
  ],
  MaintenanceLogs: [
    'id', 'vehicleId', 'vehicleName', 'serviceDate', 'mileage',
    'description', 'cost', 'provider', 'timestamp'
  ],
  Settings: [
    'key', 'value'
  ]
};

/**
 * เพิ่มเมนูพิเศษใน Google Sheets เมื่อเปิดไฟล์
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🚐 ระบบขอใช้รถ')
    .addItem('⚙️ สร้าง/ตรวจสอบตารางฐานข้อมูล (Setup)', 'setupDatabase')
    .addItem('🗓️ แปลงวันที่ในชีตเป็นรูปแบบไทย', 'convertExistingSheetDatesToThai')
    .addItem('🔐 อนุญาตสิทธิ์ Google Slides, Drive & Email', 'authorizeGoogleServices')
    .addItem('🌐 ดูลิงก์ Web App', 'showWebAppUrl')
    .addToUi();
}

/**
 * รันฟังก์ชันนี้ 1 ครั้งในหน้า Apps Script Editor เพื่อบังคับขอสิทธิ์และทดสอบ Google Sheets, Slides, Drive และ MailApp
 */
function authorizeGoogleServices() {
  const ss = getSpreadsheet();
  const rootFolder = DriveApp.getRootFolder();

  // ทดสอบสิทธิ์ Google Slides (presentations) และ Drive Write (drive) จริง แล้วลบไฟล์ทดสอบทันที
  const testPres = SlidesApp.create('TEMP_SWYL_AUTH_CHECK');
  const testId = testPres.getId();
  testPres.saveAndClose();
  DriveApp.getFileById(testId).setTrashed(true);

  // บังคับขอสิทธิ์ MailApp (script.send_mail) เพื่อให้ส่งอีเมลอัตโนมัติได้
  const mailQuota = MailApp.getRemainingDailyQuota();

  const token = ScriptApp.getOAuthToken();
  Logger.log('✅ อนุญาตสิทธิ์ครบทุกตัวแล้ว! | SS=' + ss.getName() + ' | Drive=' + rootFolder.getName() + ' | Slides+DriveWrite=OK | MailQuota=' + mailQuota + ' | TokenLen=' + (token ? token.length : 0));
  return { success: true, message: 'อนุญาตสิทธิ์ Google Sheets, Drive, Slides และ MailApp ครบสมบูรณ์แล้ว (โควตาอีเมลวันนี้: ' + mailQuota + ')' };
}

function checkGasPermissions(adminPin) {
  requireAdmin(adminPin);
  const status = { drive: false, driveWrite: false, slides: false, mail: false, scopes: '', driveError: '', slidesError: '', mailError: '' };
  try {
    const token = ScriptApp.getOAuthToken();
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?access_token=' + encodeURIComponent(token), {
      muteHttpExceptions: true
    });
    if (res.getResponseCode() === 200) {
      const info = JSON.parse(res.getContentText() || '{}');
      const scopeStr = String(info.scope || '');
      status.scopes = scopeStr;
      status.driveWrite = scopeStr.indexOf('https://www.googleapis.com/auth/drive') !== -1 &&
        scopeStr.indexOf('https://www.googleapis.com/auth/drive ') !== -1 || /https:\/\/www\.googleapis\.com\/auth\/drive(\s|$)/.test(scopeStr);
      status.drive = status.driveWrite || scopeStr.indexOf('drive.readonly') !== -1;
      status.slides = /https:\/\/www\.googleapis\.com\/auth\/presentations(\s|$)/.test(scopeStr);
      status.mail = /https:\/\/www\.googleapis\.com\/auth\/script\.send_mail(\s|$)/.test(scopeStr);
      if (!status.driveWrite) status.driveError = 'Token ปัจจุบันยังไม่มีสิทธิ์ drive เต็ม (มีสิทธิ์เฉพาะ: ' + scopeStr + ')';
      if (!status.slides) status.slidesError = 'Token ปัจจุบันยังไม่มีสิทธิ์ presentations';
      if (!status.mail) status.mailError = 'ยังไม่มีสิทธิ์ script.send_mail (กรุณาเพิ่มใน appsscript.json และรัน authorizeGoogleServices)';
      return status;
    }
  } catch (e) {}

  try {
    DriveApp.getRootFolder().getName();
    status.drive = true;
  } catch (e) {
    status.driveError = String(e && e.message ? e.message : e);
  }
  return status;
}

function showWebAppUrl() {
  const url = ScriptApp.getService().getUrl();
  const ui = SpreadsheetApp.getUi();
  if (url) {
    ui.alert('ลิงก์ Web App ปัจจุบัน', url, ui.ButtonSet.OK);
  } else {
    ui.alert('ยังไม่ได้ Deploy', 'กรุณากด Deploy > New deployment > Web app ก่อนครับ', ui.ButtonSet.OK);
  }
}

/**
 * แสดงผลหน้าเว็บแอป (Entry Point)
 */
function doGet(e) {
  const template = HtmlService.createTemplateFromFile('Index');
  template.initialBookingId = (e && e.parameter && e.parameter.bookingId) ? e.parameter.bookingId : '';
  template.initialView = (e && e.parameter && (e.parameter.view || e.parameter.page)) ? String(e.parameter.view || e.parameter.page) : '';
  template.initialDriverId = (e && e.parameter && e.parameter.driverId) ? String(e.parameter.driverId) : '';
  return template
    .evaluate()
    .setTitle('ระบบขอใช้รถ | โรงเรียนเฉลิมพระเกียรติสมเด็จพระศรีนครินทร์ ยะลา')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * โหลดไฟล์ HTML ย่อยมาแทรกในหน้าหลัก (เช่น <?!= include('PageBooking'); ?>)
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * แคชระดับต่อ 1 การเรียกใช้ (Execution Cache) ลดการอ่านชีตและตรวจ Header ซ้ำซ้อน
 */
const _EXEC_CACHE = {
  spreadsheet: null,
  checkedSheets: {},
  settingsMap: null,
  clientBaseUrl: ''
};

function sanitizeClientOriginGs(rawOrigin) {
  const val = String(rawOrigin || '').trim().replace(/\/+$/, '');
  if (!val) return '';
  if (/^(https:\/\/[a-z0-9.-]+(?::\d+)?|http:\/\/(localhost|127\.0\.0\.1)(?::\d+)?)$/i.test(val)) {
    return val;
  }
  return '';
}

function getClientAppBaseUrlGs() {
  if (_EXEC_CACHE.clientBaseUrl) return _EXEC_CACHE.clientBaseUrl;
  try {
    return ScriptApp.getService().getUrl() || '';
  } catch (e) {
    return '';
  }
}

/**
 * เชื่อมต่อ Google Spreadsheet (รองรับทั้งแบบผูกกับชีตและแบบ Standalone)
 */
function getSpreadsheet() {
  if (_EXEC_CACHE.spreadsheet) return _EXEC_CACHE.spreadsheet;

  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) {
    _EXEC_CACHE.spreadsheet = ss;
    return ss;
  }

  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('SPREADSHEET_ID');
  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
      _EXEC_CACHE.spreadsheet = ss;
      return ss;
    } catch (err) {
      Logger.log('Cannot open saved spreadsheet ID: ' + err);
    }
  }

  // สร้าง Google Sheet ใหม่อัตโนมัติหากยังไม่มี
  ss = SpreadsheetApp.create('ฐานข้อมูลระบบขอใช้รถ_SWYL');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  _EXEC_CACHE.spreadsheet = ss;
  return ss;
}

/**
 * สร้างชีตและหัวตารางทั้งหมดอัตโนมัติ
 */
function setupDatabase() {
  const ss = getSpreadsheet();
  Object.keys(HEADERS).forEach(function(sheetName) {
    let sheet = ss.getSheetByName(sheetName);
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    const headers = HEADERS[sheetName];
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setBackground('#0f172a')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
      sheet.setFrozenRows(1);
    } else {
      ensureMissingHeaders(sheet, headers);
    }
    if (sheetName === SHEET_NAMES.BOOKINGS) {
      sheet.getRange('A:A').setNumberFormat('@');
    }
  });

  // ลบ Sheet1 เริ่มต้นถ้ามีและมีชีตอื่นแล้ว
  const defaultSheet = ss.getSheetByName('Sheet1') || ss.getSheetByName('แผ่น1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  // เพิ่มค่าเริ่มต้นใน Settings หากยังไม่มี
  const settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (settingsSheet.getLastRow() <= 1) {
    const defaultSettings = [
      ['lineToken', ''],
      ['lineGroupId', ''],
      ['lineAltText', ''],
      ['telegramBotToken', ''],
      ['telegramChatId', ''],
      ['enableLine', 'false'],
      ['enableTelegram', 'false'],
      ['enableRequesterEmail', 'true'],
      ['adminEmails', DEFAULT_ADMIN_EMAIL],
      ['adminPin', DEFAULT_ADMIN_PIN],
      ['type3PdfFolderId', DEFAULT_TYPE3_PDF_FOLDER_ID],
      ['autoGenerateType3Pdf', 'true']
    ];
    settingsSheet.getRange(2, 1, defaultSettings.length, 2).setValues(defaultSettings);
  }

  return {
    success: true,
    spreadsheetUrl: ss.getUrl(),
    spreadsheetId: ss.getId()
  };
}

function ensureMissingHeaders(sheet, expectedHeaders) {
  const lastCol = sheet.getLastColumn();
  if (lastCol === 0) return;
  const currentHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h || '').trim(); });
  const missing = expectedHeaders.filter(function(h) { return currentHeaders.indexOf(h) === -1; });
  if (missing.length > 0) {
    const startCol = lastCol + 1;
    sheet.getRange(1, startCol, 1, missing.length).setValues([missing]);
    sheet.getRange(1, startCol, 1, missing.length)
      .setBackground('#0f172a')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
  }
}

function getOrCreateSheet(sheetName) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    setupDatabase();
    sheet = ss.getSheetByName(sheetName);
    _EXEC_CACHE.checkedSheets[sheetName] = true;
  } else if (HEADERS[sheetName] && !_EXEC_CACHE.checkedSheets[sheetName]) {
    ensureMissingHeaders(sheet, HEADERS[sheetName]);
    _EXEC_CACHE.checkedSheets[sheetName] = true;
  }
  return sheet;
}

/**
 * แปลงแถวในชีตเป็น Array ของ Object
 */
function readSheetObjects(sheetName) {
  const sheet = getOrCreateSheet(sheetName);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0];
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (!row[0] && row.join('') === '') continue;
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      let val = row[j];
      if (val instanceof Date) {
        val = val.toISOString();
      }
      obj[headers[j]] = val;
    }
    rows.push(obj);
  }
  return rows;
}

function getSheetActualHeaders(sheet, headerKey) {
  const lastCol = sheet.getLastColumn();
  if (lastCol <= 0) return HEADERS[headerKey] || [];
  const row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  return row1.map(function(h) { return String(h || '').trim(); });
}

function readSingleRowObject(sheet, rowIndex, headerKey) {
  const headers = getSheetActualHeaders(sheet, headerKey);
  const values = sheet.getRange(rowIndex, 1, 1, headers.length).getValues()[0];
  const obj = {};
  for (let i = 0; i < headers.length; i++) {
    let val = values[i];
    if (val instanceof Date) val = val.toISOString();
    if (headers[i]) {
      obj[headers[i]] = val;
    }
  }
  return obj;
}

function objectToSheetRowByHeaders(headers, obj) {
  return headers.map(function(key) {
    const val = obj[key];
    if (val === undefined || val === null) return '';
    if (Array.isArray(val)) return JSON.stringify(val);
    if (typeof val === 'boolean') return val ? 'true' : 'false';
    return val;
  });
}

function writeObjectToSheetRow(sheet, rowIndex, obj, headerKey) {
  const headers = getSheetActualHeaders(sheet, headerKey);
  const rowVals = objectToSheetRowByHeaders(headers, obj);
  sheet.getRange(rowIndex, 1, 1, headers.length).setValues([rowVals]);
}

function updateSheetCellByHeader(sheet, rowIndex, headerKey, colName, value) {
  const headers = getSheetActualHeaders(sheet, headerKey);
  const idx = headers.indexOf(colName);
  if (idx !== -1) {
    sheet.getRange(rowIndex, idx + 1).setValue(value);
  }
}

/**
 * แปลง Object เป็น Row ตามลำดับ Header
 */
function objectToRow(sheetName, obj) {
  const headers = HEADERS[sheetName];
  return headers.map(function(key) {
    const val = obj[key];
    if (val === undefined || val === null) return '';
    if (Array.isArray(val)) return JSON.stringify(val);
    if (typeof val === 'boolean') return val ? 'true' : 'false';
    return val;
  });
}

function formatBookingRecord(b) {
  return {
    id: String(b.id || ''),
    requester: String(b.requester || ''),
    requesterPos: String(b.requesterPos || ''),
    vehicles: String(b.vehicles || ''),
    purpose: String(b.purpose || ''),
    origin: String(b.origin || ''),
    destination: String(b.destination || ''),
    start: toIsoStringSafe(b.start),
    end: toIsoStringSafe(b.end),
    contact: String(b.contact || ''),
    passengers: b.passengers !== '' && b.passengers !== undefined ? Number(b.passengers) : undefined,
    timestamp: b.timestamp ? toIsoStringSafe(b.timestamp) : undefined,
    userId: String(b.userId || ''),
    userEmail: String(b.userEmail || ''),
    status: String(b.status || 'pending'),
    driverId: String(b.driverId || ''),
    driverName: String(b.driverName || ''),
    licensePlate: String(b.licensePlate || ''),
    startMile: String(b.startMile || ''),
    endMile: String(b.endMile || ''),
    distance: String(b.distance || ''),
    rating: b.rating !== '' && b.rating !== undefined ? Number(b.rating) : undefined,
    review: String(b.review || ''),
    ratingTags: parseVehiclesField(b.ratingTags),
    reviewAt: b.reviewAt ? toIsoStringSafe(b.reviewAt) : undefined,
    updatedAt: b.updatedAt ? toIsoStringSafe(b.updatedAt) : undefined,
    type3PdfFileId: String(b.type3PdfFileId || ''),
    type3PdfUrl: String(b.type3PdfUrl || ''),
    type3PdfUpdatedAt: b.type3PdfUpdatedAt ? toIsoStringSafe(b.type3PdfUpdatedAt) : undefined
  };
}

const THAI_MONTHS_SHORT_GS = [
  'ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.',
  'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'
];
const THAI_MONTHS_FULL_GS = [
  'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
  'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
];
const BOOKING_DATETIME_COLS_GS = ['start', 'end', 'timestamp', 'reviewAt', 'updatedAt', 'type3PdfUpdatedAt'];

function pad2Gs(n) {
  return String(n).padStart(2, '0');
}

function pad4Gs(n) {
  return String(n).padStart(4, '0');
}

function resolveThaiMonthIndexGs(rawMonth) {
  const clean = String(rawMonth || '').replace(/\s+/g, '').trim();
  if (!clean) return -1;
  let idx = THAI_MONTHS_SHORT_GS.indexOf(clean);
  if (idx !== -1) return idx;
  idx = THAI_MONTHS_FULL_GS.indexOf(clean);
  if (idx !== -1) return idx;
  const withDot = clean.charAt(clean.length - 1) === '.' ? clean : clean + '.';
  idx = THAI_MONTHS_SHORT_GS.indexOf(withDot);
  if (idx !== -1) return idx;
  const noDot = clean.replace(/\./g, '');
  for (let i = 0; i < THAI_MONTHS_SHORT_GS.length; i++) {
    if (THAI_MONTHS_SHORT_GS[i].replace(/\./g, '') === noDot) return i;
  }
  return -1;
}

function parseDateGs(val) {
  if (val === undefined || val === null || val === '') return null;
  if (val instanceof Date) {
    return !isNaN(val.getTime()) ? val : null;
  }
  if (typeof val === 'number') {
    const numDate = new Date(val);
    return !isNaN(numDate.getTime()) ? numDate : null;
  }

  const str = String(val).replace(/\s+/g, ' ').trim();
  if (!str) return null;

  // รองรับรูปแบบไทย เช่น "11 ธ.ค. 2569 12.30 น.", "5 ธ.ค.69 20.00 น.", "5 ธันวาคม 2569 เวลา 20:00 น."
  const thaiMatch = str.match(
    /^(\d{1,2})\s*([\u0E00-\u0E7F.]+?)\s*(\d{2,4})(?:\s*(?:เวลา)?\s*(\d{1,2})[.:](\d{2})(?:[.:](\d{2}))?\s*(?:น\.?)?)?$/
  );
  if (thaiMatch) {
    const day = parseInt(thaiMatch[1], 10);
    const monthIdx = resolveThaiMonthIndexGs(thaiMatch[2]);
    const yearStr = thaiMatch[3];
    if (monthIdx !== -1 && day >= 1 && day <= 31) {
      let yNum = parseInt(yearStr, 10);
      let adYear = yNum;
      if (yearStr.length === 2) {
        const curBeCentury = Math.floor((new Date().getFullYear() + 543) / 100) * 100;
        adYear = (curBeCentury + yNum) - 543;
      } else if (yNum >= 2400) {
        adYear = yNum - 543;
      }
      const hh = thaiMatch[4] !== undefined ? parseInt(thaiMatch[4], 10) : 0;
      const mm = thaiMatch[5] !== undefined ? parseInt(thaiMatch[5], 10) : 0;
      const ss = thaiMatch[6] !== undefined ? parseInt(thaiMatch[6], 10) : 0;
      const isoBangkok =
        pad4Gs(adYear) + '-' + pad2Gs(monthIdx + 1) + '-' + pad2Gs(day) +
        'T' + pad2Gs(hh) + ':' + pad2Gs(mm) + ':' + pad2Gs(ss) + '+07:00';
      const parsedThai = new Date(isoBangkok);
      if (!isNaN(parsedThai.getTime())) return parsedThai;
    }
  }

  // รองรับรูปแบบตัวเลข dd/MM/yyyy HH:mm หรือ dd/MM/yyyy HH.mm (ทั้ง พ.ศ. และ ค.ศ.)
  const slashMatch = str.match(
    /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\s*(?:เวลา)?\s*(\d{1,2})[.:](\d{2})(?:[.:](\d{2}))?\s*(?:น\.?)?)?$/
  );
  if (slashMatch) {
    const day = parseInt(slashMatch[1], 10);
    const month = parseInt(slashMatch[2], 10);
    const yearStr = slashMatch[3];
    if (day >= 1 && day <= 31 && month >= 1 && month <= 12) {
      let yNum = parseInt(yearStr, 10);
      let adYear = yNum;
      if (yearStr.length === 2) {
        const curBeCentury = Math.floor((new Date().getFullYear() + 543) / 100) * 100;
        adYear = (curBeCentury + yNum) - 543;
      } else if (yNum >= 2400) {
        adYear = yNum - 543;
      }
      const hh = slashMatch[4] !== undefined ? parseInt(slashMatch[4], 10) : 0;
      const mm = slashMatch[5] !== undefined ? parseInt(slashMatch[5], 10) : 0;
      const ss = slashMatch[6] !== undefined ? parseInt(slashMatch[6], 10) : 0;
      const isoSlash =
        pad4Gs(adYear) + '-' + pad2Gs(month) + '-' + pad2Gs(day) +
        'T' + pad2Gs(hh) + ':' + pad2Gs(mm) + ':' + pad2Gs(ss) + '+07:00';
      const parsedSlash = new Date(isoSlash);
      if (!isNaN(parsedSlash.getTime())) return parsedSlash;
    }
  }

  const d = new Date(str);
  return !isNaN(d.getTime()) ? d : null;
}

function formatThaiSheetDateTimeGs(val) {
  if (val === undefined || val === null || val === '') return '';
  const d = parseDateGs(val);
  if (!d) return String(val);
  const day = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'd'));
  const monthIdx = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'M')) - 1;
  const beYear = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy')) + 543;
  const hm = Utilities.formatDate(d, 'Asia/Bangkok', 'HH.mm');
  return day + ' ' + (THAI_MONTHS_SHORT_GS[monthIdx] || '') + ' ' + beYear + ' ' + hm + ' น.';
}

function formatThaiSheetDateOnlyGs(val) {
  if (val === undefined || val === null || val === '') return '';
  const d = parseDateGs(val);
  if (!d) return String(val);
  const day = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'd'));
  const monthIdx = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'M')) - 1;
  const beYear = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy')) + 543;
  return day + ' ' + (THAI_MONTHS_SHORT_GS[monthIdx] || '') + ' ' + beYear;
}

function normalizeBookingDateFieldsForSheetGs(obj) {
  if (!obj) return obj;
  BOOKING_DATETIME_COLS_GS.forEach(function(col) {
    if (obj[col] !== undefined && obj[col] !== null && String(obj[col]).trim() !== '') {
      obj[col] = formatThaiSheetDateTimeGs(obj[col]);
    }
  });
  return obj;
}

function applyPlainTextDateFormatGs(sheet, headerKey, startRow, numRows, headersOverride) {
  try {
    if (!sheet || startRow < 2 || numRows < 1) return;
    const headers = headersOverride || getSheetActualHeaders(sheet, headerKey);
    const cols = headerKey === 'Bookings'
      ? BOOKING_DATETIME_COLS_GS
      : (headerKey === 'DriverRatings'
        ? ['timestamp']
        : (headerKey === 'MaintenanceLogs' ? ['serviceDate', 'timestamp'] : []));
    cols.forEach(function(colName) {
      const idx = headers.indexOf(colName);
      if (idx !== -1) {
        sheet.getRange(startRow, idx + 1, numRows, 1).setNumberFormat('@');
      }
    });
  } catch (e) {
    Logger.log('applyPlainTextDateFormatGs warning: ' + e);
  }
}

function migrateSheetDateColumnsToThaiGs(sheetName, headerKey, dateTimeCols, dateOnlyCols) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return 0;
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 1 || lastCol === 0) return 0;

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) { return String(h || '').trim(); });
  const targetSpecs = [];
  (dateTimeCols || []).forEach(function(col) {
    const idx = headers.indexOf(col);
    if (idx !== -1) targetSpecs.push({ colIdx: idx + 1, mode: 'datetime' });
  });
  (dateOnlyCols || []).forEach(function(col) {
    const idx = headers.indexOf(col);
    if (idx !== -1) targetSpecs.push({ colIdx: idx + 1, mode: 'dateonly' });
  });

  let updatedCells = 0;
  targetSpecs.forEach(function(spec) {
    const range = sheet.getRange(2, spec.colIdx, lastRow - 1, 1);
    range.setNumberFormat('@');
    const colValues = range.getValues();
    let colChanged = false;
    for (let r = 0; r < colValues.length; r++) {
      const raw = colValues[r][0];
      if (raw === '' || raw === null || raw === undefined) continue;
      const formatted = spec.mode === 'dateonly'
        ? formatThaiSheetDateOnlyGs(raw)
        : formatThaiSheetDateTimeGs(raw);
      if (formatted && (raw instanceof Date || String(raw) !== formatted)) {
        colValues[r][0] = formatted;
        colChanged = true;
        updatedCells++;
      }
    }
    if (colChanged) {
      range.setValues(colValues);
    }
  });
  return updatedCells;
}

function convertExistingSheetDatesToThai() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    let totalUpdated = 0;
    totalUpdated += migrateSheetDateColumnsToThaiGs(SHEET_NAMES.BOOKINGS, 'Bookings', BOOKING_DATETIME_COLS_GS, []);
    totalUpdated += migrateSheetDateColumnsToThaiGs(SHEET_NAMES.DRIVER_RATINGS, 'DriverRatings', ['timestamp'], []);
    totalUpdated += migrateSheetDateColumnsToThaiGs(SHEET_NAMES.MAINTENANCE_LOGS, 'MaintenanceLogs', ['timestamp'], ['serviceDate']);
    SpreadsheetApp.flush();
    PropertiesService.getScriptProperties().setProperty('SWYL_THAI_SHEET_DATES_V1', '1');
    if (totalUpdated > 0) bumpDataRevisionGs();
    return { success: true, updatedCells: totalUpdated };
  } catch (err) {
    Logger.log('convertExistingSheetDatesToThai warning: ' + err);
    return { success: false, message: err && err.message ? err.message : String(err) };
  } finally {
    lock.releaseLock();
  }
}

function migrateSheetDatesToThaiIfNeededGs() {
  try {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('SWYL_THAI_SHEET_DATES_V1') === '1') return;
    convertExistingSheetDatesToThai();
  } catch (e) {
    Logger.log('migrateSheetDatesToThaiIfNeededGs warning: ' + e);
  }
}

function toIsoStringSafe(val) {
  if (!val) return '';
  const d = parseDateGs(val);
  if (d) return d.toISOString();
  return String(val);
}

function parseVehiclesField(val) {
  if (Array.isArray(val)) return val;
  if (!val) return [];
  try {
    const parsed = JSON.parse(val);
    if (Array.isArray(parsed)) return parsed;
  } catch (e) {}
  return String(val).split(',').map(function(s) { return s.trim(); }).filter(Boolean);
}

function getSettingsMap(forceRefresh) {
  if (!forceRefresh && _EXEC_CACHE.settingsMap) {
    return _EXEC_CACHE.settingsMap;
  }
  const sheet = getOrCreateSheet(SHEET_NAMES.SETTINGS);
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 2);
  const map = {};
  if (lastRow >= 1) {
    const values = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
    const headerRow = (values[0] || []).map(function(h) { return String(h || '').trim().toLowerCase(); });
    let keyCol = headerRow.indexOf('key');
    let valCol = headerRow.indexOf('value');
    const hasHeaderRow = keyCol !== -1 && valCol !== -1;
    if (!hasHeaderRow) {
      keyCol = 0;
      valCol = 1;
    }
    const startRow = hasHeaderRow ? 1 : 0;
    for (let i = startRow; i < values.length; i++) {
      const k = String((values[i] && values[i][keyCol]) || '').trim();
      if (!k) continue;
      map[k] = String((values[i] && values[i][valCol]) !== undefined ? values[i][valCol] : '');
    }
  }
  _EXEC_CACHE.settingsMap = map;
  return map;
}

function isAutoType3PdfEnabledGs() {
  const settings = getSettingsMap();
  const autoEnabled = String(settings.autoGenerateType3Pdf !== undefined ? settings.autoGenerateType3Pdf : 'true').toLowerCase() !== 'false';
  const templateId = extractSlideIdGs(settings.type3SlideTemplateId);
  return Boolean(autoEnabled && templateId);
}

function getUserContext(adminPinAttempt) {
  let email = '';
  try {
    email = Session.getActiveUser().getEmail() || '';
  } catch (e) {
    email = '';
  }

  const settings = getSettingsMap();
  const adminEmails = String(settings.adminEmails || DEFAULT_ADMIN_EMAIL)
    .toLowerCase()
    .split(',')
    .map(function(s) { return s.trim(); })
    .filter(Boolean);

  const savedPin = String(settings.adminPin || DEFAULT_ADMIN_PIN);
  const isEmailAdmin = email && adminEmails.indexOf(email.toLowerCase()) !== -1;
  const isPinAdmin = adminPinAttempt && savedPin && String(adminPinAttempt) === savedPin;

  return {
    email: email,
    userId: email || 'guest',
    isAdmin: Boolean(isEmailAdmin || isPinAdmin)
  };
}

function requireAdmin(adminPinAttempt) {
  const ctx = getUserContext(adminPinAttempt);
  if (!ctx.isAdmin) {
    throw new Error('ไม่มีสิทธิ์ผู้ดูแลระบบ (กรุณาเข้าสู่ระบบ Admin)');
  }
  return ctx;
}

function getDataRevisionGs() {
  try {
    const props = PropertiesService.getScriptProperties();
    let rev = props.getProperty('SWYL_DATA_REV');
    if (!rev) {
      rev = String(Date.now());
      props.setProperty('SWYL_DATA_REV', rev);
    }
    return rev;
  } catch (e) {
    return String(Date.now());
  }
}

function bumpDataRevisionGs() {
  try {
    const rev = String(Date.now());
    PropertiesService.getScriptProperties().setProperty('SWYL_DATA_REV', rev);
    return rev;
  } catch (e) {
    return String(Date.now());
  }
}

/**
 * โหลดข้อมูลทั้งหมดสำหรับหน้าแรก (ลดจำนวนครั้งในการเรียก Server)
 */
function getInitialData(adminPinAttempt) {
  const ss = getSpreadsheet();
  getOrCreateSheet(SHEET_NAMES.BOOKINGS);
  migrateSheetDatesToThaiIfNeededGs();

  const userCtx = getUserContext(adminPinAttempt);
  const bookings = fetchBookings();
  const drivers = fetchDrivers();
  const positionVehicles = fetchPositionVehicles();
  const centralVehicles = fetchCentralVehicles();
  const maintenanceLogs = fetchMaintenanceLogs();

  const settingsMap = getSettingsMap();
  const folderId = extractDriveFolderIdGs(settingsMap.type3PdfFolderId) || DEFAULT_TYPE3_PDF_FOLDER_ID;
  let settings = null;
  if (userCtx.isAdmin) {
    settings = getNotificationSettings(adminPinAttempt);
  }

  return {
    rev: getDataRevisionGs(),
    user: {
      uid: userCtx.userId,
      email: userCtx.email,
      displayName: userCtx.email ? userCtx.email.split('@')[0] : 'ผู้ใช้งานทั่วไป',
      isAdmin: userCtx.isAdmin
    },
    spreadsheetUrl: ss.getUrl(),
    webAppUrl: getClientAppBaseUrlGs(),
    bookings: bookings,
    drivers: drivers,
    positionVehicles: positionVehicles,
    centralVehicles: centralVehicles,
    maintenanceLogs: maintenanceLogs,
    settings: settings,
    type3Config: {
      hasTemplate: Boolean(extractSlideIdGs(settingsMap.type3SlideTemplateId)),
      type3SlideTemplateId: userCtx.isAdmin ? extractSlideIdGs(settingsMap.type3SlideTemplateId) : '',
      pdfFolderId: folderId,
      pdfFolderUrl: 'https://drive.google.com/drive/folders/' + folderId,
      autoGenerate: String(settingsMap.autoGenerateType3Pdf !== undefined ? settingsMap.autoGenerateType3Pdf : 'true').toLowerCase() !== 'false'
    }
  };
}

/**
 * ตรวจสอบการเปลี่ยนแปลงข้อมูลแบบเบาและรวดเร็ว (สำหรับระบบ Real-time Auto-Sync)
 */
function getRealtimeSyncState(lastKnownRev, adminPinAttempt) {
  const currentRev = getDataRevisionGs();
  if (lastKnownRev && currentRev === String(lastKnownRev)) {
    return { changed: false, rev: currentRev };
  }

  const userCtx = getUserContext(adminPinAttempt);
  return {
    changed: true,
    rev: currentRev,
    isAdmin: userCtx.isAdmin,
    bookings: fetchBookings(),
    drivers: fetchDrivers(),
    positionVehicles: fetchPositionVehicles(),
    centralVehicles: fetchCentralVehicles(),
    maintenanceLogs: fetchMaintenanceLogs(),
    settings: userCtx.isAdmin ? getNotificationSettings(adminPinAttempt) : null
  };
}

function verifyAdminPin(pin) {
  const ctx = getUserContext(pin);
  return {
    success: ctx.isAdmin,
    isAdmin: ctx.isAdmin,
    email: ctx.email,
    settings: ctx.isAdmin ? getNotificationSettings(pin) : null
  };
}

// ============================================================================
// BOOKINGS API
// ============================================================================

function fetchBookings() {
  const raw = readSheetObjects(SHEET_NAMES.BOOKINGS);
  return raw.map(formatBookingRecord).sort(function(a, b) {
    return new Date(b.start).getTime() - new Date(a.start).getTime();
  });
}

function checkAvailabilityInternal(vehiclesStr, startDate, endDate, excludeId) {
  const allBookings = fetchBookings();
  const requestedVehicles = String(vehiclesStr).split(',').map(function(v) { return v.trim(); }).filter(Boolean);
  const unavailableVehicles = [];

  const startMs = startDate.getTime();
  const endMs = endDate.getTime();

  const overlapping = allBookings.filter(function(b) {
    if (excludeId && b.id === excludeId) return false;
    if (b.status === 'cancelled' || b.status === 'rejected') return false;
    const bStart = new Date(b.start).getTime();
    const bEnd = new Date(b.end).getTime();
    return startMs < bEnd && bStart < endMs;
  });

  overlapping.forEach(function(b) {
    const bookedVehicles = String(b.vehicles).split(',').map(function(v) { return v.trim(); });
    requestedVehicles.forEach(function(v) {
      if (bookedVehicles.indexOf(v) !== -1 && unavailableVehicles.indexOf(v) === -1) {
        unavailableVehicles.push(v);
      }
    });
  });

  return {
    available: unavailableVehicles.length === 0,
    unavailableVehicles: unavailableVehicles
  };
}

function findConflictingDriverBookingGs(driverId, driverName, startDate, endDate, excludeBookingId) {
  const cleanDriverId = String(driverId || '').trim();
  const cleanDriverName = String(driverName || '').trim();
  if (!cleanDriverId && !cleanDriverName) return null;

  const parsedStart = parseDateGs(startDate);
  const parsedEnd = parseDateGs(endDate);
  const startMs = parsedStart ? parsedStart.getTime() : NaN;
  const endMs = parsedEnd ? parsedEnd.getTime() : NaN;
  if (isNaN(startMs) || isNaN(endMs)) return null;

  const allBookings = fetchBookings();
  for (let i = 0; i < allBookings.length; i++) {
    const other = allBookings[i];
    if (excludeBookingId && String(other.id) === String(excludeBookingId)) continue;
    if (String(other.status || '') !== 'approved') continue;

    const sameDriver =
      (cleanDriverId && String(other.driverId || '').trim() === cleanDriverId) ||
      (cleanDriverName && String(other.driverName || '').trim() === cleanDriverName);
    if (!sameDriver) continue;

    const oStartDate = parseDateGs(other.start);
    const oEndDate = parseDateGs(other.end);
    const oStart = oStartDate ? oStartDate.getTime() : NaN;
    const oEnd = oEndDate ? oEndDate.getTime() : NaN;
    if (!isNaN(oStart) && !isNaN(oEnd) && startMs < oEnd && oStart < endMs) {
      return other;
    }
  }
  return null;
}

function formatDriverConflictMessageGs(driverName, conflictBooking) {
  let timeRange = '';
  try {
    const sDate = parseDateGs(conflictBooking.start);
    const eDate = parseDateGs(conflictBooking.end);
    if (sDate && eDate) {
      const sThaiDate = formatThaiSheetDateOnlyGs(sDate);
      const sHM = Utilities.formatDate(sDate, 'Asia/Bangkok', 'HH.mm');
      const eHM = Utilities.formatDate(eDate, 'Asia/Bangkok', 'HH.mm');
      timeRange = ' (' + sThaiDate + ' ' + sHM + '-' + eHM + ' น.)';
    }
  } catch (e) {}
  return 'ไม่สามารถมอบหมาย ' + driverName + ' ซ้ำได้ เนื่องจากมีภารกิจคำขอ #' + conflictBooking.id + ' ไป ' + (conflictBooking.destination || '-') + timeRange + ' อยู่แล้ว';
}

/**
 * สร้างรหัสคำขอใช้รถอัตโนมัติในรูปแบบ 001/2569 (รันตามปี พ.ศ. และรีเซ็ตเป็น 001 เมื่อขึ้นปีใหม่)
 */
function generateNextBookingId(sheet) {
  const currentAdYear = Number(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy'));
  const thaiYear = String(currentAdYear + 543);
  const lastRow = sheet.getLastRow();
  let maxSeq = 0;

  if (lastRow > 1) {
    const idValues = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    for (let i = 0; i < idValues.length; i++) {
      const val = String(idValues[i][0] || '').trim();
      const match = val.match(/^(\d+)\/(\d{4})$/);
      if (match && match[2] === thaiYear) {
        const num = parseInt(match[1], 10);
        if (!isNaN(num) && num > maxSeq) {
          maxSeq = num;
        }
      }
    }
  }

  const nextSeq = maxSeq + 1;
  return String(nextSeq).padStart(3, '0') + '/' + thaiYear;
}

function submitBooking(data) {
  const lock = LockService.getScriptLock();
  let lockHeld = false;
  try {
    lock.waitLock(15000);
    lockHeld = true;

    const start = parseDateGs(data.start);
    const end = parseDateGs(data.end);
    if (!start || !end || start >= end) {
      return { success: false, message: 'วันเวลาเดินทางไม่ถูกต้อง' };
    }

    const avail = checkAvailabilityInternal(data.vehicles, start, end);
    if (!avail.available) {
      return {
        success: false,
        error: 'vehicle_unavailable',
        unavailable: avail.unavailableVehicles,
        message: 'รถบางคันไม่ว่างในช่วงเวลาที่เลือก'
      };
    }

    const userCtx = getUserContext();
    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const id = generateNextBookingId(sheet);
    const nowThai = formatThaiSheetDateTimeGs(new Date());

    const cleanRequesterEmail = sanitizeEmailInputGs(data.userEmail || userCtx.email || '');

    const record = {
      id: id,
      requester: data.requester || '',
      requesterPos: data.requesterPos || '',
      vehicles: data.vehicles || '',
      purpose: data.purpose || '',
      origin: data.origin || '',
      destination: data.destination || '',
      start: formatThaiSheetDateTimeGs(start),
      end: formatThaiSheetDateTimeGs(end),
      contact: "'" + String(data.contact || ''),
      passengers: data.passengers || '',
      timestamp: nowThai,
      userId: data.userId || userCtx.userId,
      userEmail: cleanRequesterEmail,
      status: 'pending',
      driverId: data.driverId || '',
      driverName: data.driverName || '',
      licensePlate: data.licensePlate || '',
      startMile: '',
      endMile: '',
      distance: '',
      rating: '',
      review: '',
      reviewAt: '',
      updatedAt: '',
      type3PdfFileId: '',
      type3PdfUrl: '',
      type3PdfUpdatedAt: ''
    };

    const actualHeaders = getSheetActualHeaders(sheet, 'Bookings');
    const rowValues = objectToSheetRowByHeaders(actualHeaders, record);
    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1).setNumberFormat('@');
    applyPlainTextDateFormatGs(sheet, 'Bookings', nextRow, 1, actualHeaders);
    sheet.getRange(nextRow, 1, 1, rowValues.length).setValues([rowValues]);
    SpreadsheetApp.flush();
    bumpDataRevisionGs();

    // ปลด Lock ทันทีหลังเขียนชีต เพื่อไม่ให้บล็อกการเรียกใช้พร้อมกันและป้องกัน DEADLINE_EXCEEDED
    lock.releaseLock();
    lockHeld = false;

    const shouldGenPdf = isAutoType3PdfEnabledGs();

    // ระบบแจ้งเตือนที่ 1: แจ้งเข้า Telegram แบบการ์ดพร้อมปุ่มกดเมื่อมีการขอใช้รถใหม่
    let telegramResult = { success: false };
    try {
      const appUrl = getClientAppBaseUrlGs();
      const actionUrl = appUrl ? appUrl + '?bookingId=' + encodeURIComponent(id) : '';
      const hasHttpsBtn = /^https:\/\//i.test(actionUrl);
      const startThai = formatThaiDateTimeForEmailGs(start);
      const endThai = formatThaiDateTimeForEmailGs(end);
      const cleanPhone = String(record.contact || '').replace(/^'/, '').trim();
      const detailLines = [
        '👤 <b>ผู้ขอใช้รถ:</b> ' + escapeHtml(record.requester) + (record.requesterPos ? ' (' + escapeHtml(record.requesterPos) + ')' : ''),
        cleanPhone ? '📞 <b>เบอร์ติดต่อ:</b> <code>' + escapeHtml(cleanPhone) + '</code>' : '',
        '🚘 <b>รถที่ขอใช้:</b> ' + escapeHtml(record.vehicles),
        record.passengers ? '👥 <b>จำนวนผู้เดินทาง:</b> ' + escapeHtml(record.passengers) + ' คน' : '',
        '📍 <b>เส้นทาง:</b> ' + escapeHtml(record.origin || '-') + ' ➔ ' + escapeHtml(record.destination),
        record.purpose ? '📝 <b>วัตถุประสงค์:</b> ' + escapeHtml(record.purpose) : '',
        '🗓 <b>ออกเดินทาง:</b> ' + startThai,
        '🏁 <b>กลับถึง:</b> ' + endThai
      ].filter(Boolean);

      const telegramMsg =
        '🚐 <b>คำขอใช้รถราชการใหม่</b>\n' +
        '<b>รหัสคำขอ:</b> <code>' + escapeHtml(id) + '</code>  •  ⏳ <i>รออนุมัติ</i>\n\n' +
        '<blockquote>' + detailLines.join('\n') + '</blockquote>\n\n' +
        '🏫 <i>โรงเรียนเฉลิมพระเกียรติสมเด็จพระศรีนครินทร์ ยะลา</i>' +
        (actionUrl && !hasHttpsBtn ? '\n\n<a href="' + actionUrl + '">🔍 กดเพื่อตรวจสอบ อนุมัติ และมอบหมายคนขับ</a>' : '');

      telegramResult = sendNotificationInternal(telegramMsg, 'telegram', null, false, {
        buttons: hasHttpsBtn ? [{ text: '🔍 ตรวจสอบและอนุมัติคำขอ', url: actionUrl }] : []
      }) || { success: false };
      if (!telegramResult.success && telegramResult.error) {
        Logger.log('submitBooking telegram warning: ' + telegramResult.error);
      }
    } catch (notifyErr) {
      Logger.log('submitBooking notify warning: ' + notifyErr);
    }

    // ระบบแจ้งเตือนเพิ่มเติม: ส่งอีเมลยืนยันรับคำขอและลิงก์ติดตามผลถึงผู้ขอใช้รถอัตโนมัติ
    let emailResult = { sent: false };
    let emailNote = '';
    try {
      emailResult = sendRequesterStatusEmailGs(formatBookingRecord(record), 'submitted', {});
      if (emailResult && !emailResult.sent && emailResult.error) {
        emailNote = emailResult.error;
      }
    } catch (emailErr) {
      emailNote = String(emailErr && emailErr.message ? emailErr.message : emailErr);
      Logger.log('submitBooking email warning: ' + emailNote);
    }

    return {
      success: true,
      message: 'จองรถสำเร็จแล้ว',
      id: id,
      webAppUrl: getClientAppBaseUrlGs(),
      shouldGenerateType3Pdf: shouldGenPdf,
      telegramSent: Boolean(telegramResult && telegramResult.success),
      telegramError: telegramResult && !telegramResult.success ? String(telegramResult.error || '') : '',
      emailSent: Boolean(emailResult && emailResult.sent),
      emailRecipient: cleanRequesterEmail,
      emailNote: emailNote,
      type3PdfUrl: '',
      type3PdfFileId: ''
    };
  } catch (error) {
    Logger.log('submitBooking error: ' + error);
    return { success: false, message: 'เกิดข้อผิดพลาดในการบันทึกข้อมูล: ' + error.message };
  } finally {
    if (lockHeld) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function updateBooking(id, data, adminPin) {
  const lock = LockService.getScriptLock();
  let lockHeld = false;
  try {
    lock.waitLock(15000);
    lockHeld = true;

    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูลการจอง' };

    const existing = readSingleRowObject(sheet, rowIndex, 'Bookings');

    if (data.vehicles && data.start && data.end) {
      const start = parseDateGs(data.start);
      const end = parseDateGs(data.end);
      if (!start || !end || start >= end) {
        return { success: false, message: 'วันเวลาเดินทางไม่ถูกต้อง' };
      }
      const avail = checkAvailabilityInternal(data.vehicles, start, end, id);
      if (!avail.available) {
        return {
          success: false,
          error: 'vehicle_unavailable',
          unavailable: avail.unavailableVehicles,
          message: 'รถบางคันไม่ว่างในช่วงเวลาที่เลือก'
        };
      }
      existing.start = formatThaiSheetDateTimeGs(start);
      existing.end = formatThaiSheetDateTimeGs(end);
    }

    Object.keys(data).forEach(function(k) {
      if (k !== 'id' && k !== 'start' && k !== 'end' && data[k] !== undefined) {
        if (k === 'contact') {
          existing[k] = "'" + String(data[k]);
        } else if (k === 'userEmail') {
          const clean = sanitizeEmailInputGs(data[k]);
          if (clean) existing[k] = clean;
        } else {
          existing[k] = data[k];
        }
      }
    });
    if (existing.contact && String(existing.contact).charAt(0) !== "'") {
      existing.contact = "'" + String(existing.contact);
    }
    existing.updatedAt = formatThaiSheetDateTimeGs(new Date());
    normalizeBookingDateFieldsForSheetGs(existing);

    sheet.getRange(rowIndex, 1).setNumberFormat('@');
    applyPlainTextDateFormatGs(sheet, 'Bookings', rowIndex, 1);
    writeObjectToSheetRow(sheet, rowIndex, existing, 'Bookings');
    SpreadsheetApp.flush();
    bumpDataRevisionGs();

    lock.releaseLock();
    lockHeld = false;

    return {
      success: true,
      id: id,
      message: 'แก้ไขข้อมูลสำเร็จแล้ว',
      shouldGenerateType3Pdf: isAutoType3PdfEnabledGs(),
      type3PdfUrl: existing.type3PdfUrl || '',
      type3PdfFileId: existing.type3PdfFileId || ''
    };
  } catch (error) {
    Logger.log('updateBooking error: ' + error);
    return { success: false, message: 'เกิดข้อผิดพลาดในการแก้ไขข้อมูล: ' + error.message };
  } finally {
    if (lockHeld) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function updateBookingTripDetails(id, data, adminPin) {
  const lock = LockService.getScriptLock();
  let lockHeld = false;
  try {
    lock.waitLock(15000);
    lockHeld = true;

    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูลการจอง' };

    const obj = readSingleRowObject(sheet, rowIndex, 'Bookings');

    if (data.driverId !== undefined) obj.driverId = String(data.driverId || '');
    if (data.driverName !== undefined) obj.driverName = String(data.driverName || '');
    if (data.licensePlate !== undefined) obj.licensePlate = String(data.licensePlate || '');
    if (data.startMile !== undefined) obj.startMile = String(data.startMile || '').trim();
    if (data.endMile !== undefined) obj.endMile = String(data.endMile || '').trim();

    if (String(obj.status || '') === 'approved' && (obj.driverId || obj.driverName)) {
      const driverConflict = findConflictingDriverBookingGs(obj.driverId, obj.driverName, obj.start, obj.end, id);
      if (driverConflict) {
        return {
          success: false,
          error: 'driver_unavailable',
          message: formatDriverConflictMessageGs(obj.driverName || 'พนักงานขับรถ', driverConflict)
        };
      }
    }

    let computedDist = data.distance !== undefined ? String(data.distance || '').trim() : String(obj.distance || '');
    if (!computedDist && obj.startMile && obj.endMile) {
      const s = parseFloat(String(obj.startMile).replace(/[^\d.]/g, ''));
      const e = parseFloat(String(obj.endMile).replace(/[^\d.]/g, ''));
      if (!isNaN(s) && !isNaN(e) && e >= s) {
        computedDist = String(Math.round((e - s) * 100) / 100);
      }
    }
    obj.distance = computedDist;
    if (obj.contact && String(obj.contact).charAt(0) !== "'") {
      obj.contact = "'" + String(obj.contact);
    }
    obj.updatedAt = formatThaiSheetDateTimeGs(new Date());
    normalizeBookingDateFieldsForSheetGs(obj);

    sheet.getRange(rowIndex, 1).setNumberFormat('@');
    applyPlainTextDateFormatGs(sheet, 'Bookings', rowIndex, 1);
    writeObjectToSheetRow(sheet, rowIndex, obj, 'Bookings');
    SpreadsheetApp.flush();
    bumpDataRevisionGs();

    lock.releaseLock();
    lockHeld = false;

    const autoPdf = tryAutoGenerateType3PdfGs(id, formatBookingRecord(obj));

    return {
      success: true,
      message: autoPdf && autoPdf.pdfUrl
        ? 'บันทึกข้อมูล พขร./ระยะทาง และอัปเดต PDF แบบที่ ๓ ทับฉบับเดิมเรียบร้อยแล้ว'
        : 'บันทึกข้อมูล พขร./ระยะทาง สำเร็จแล้ว',
      type3PdfUrl: autoPdf && autoPdf.pdfUrl ? autoPdf.pdfUrl : (obj.type3PdfUrl || ''),
      type3PdfFileId: autoPdf && autoPdf.fileId ? autoPdf.fileId : (obj.type3PdfFileId || '')
    };
  } catch (error) {
    Logger.log('updateBookingTripDetails error: ' + error);
    return { success: false, message: error.message || String(error) };
  } finally {
    if (lockHeld) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function updateDriverMileagePublic(id, data) {
  const lock = LockService.getScriptLock();
  let lockHeld = false;
  try {
    lock.waitLock(15000);
    lockHeld = true;

    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูลการจอง' };

    const obj = readSingleRowObject(sheet, rowIndex, 'Bookings');
    if (String(obj.status || '') !== 'approved') {
      return { success: false, message: 'รายการนี้ยังไม่ได้รับการอนุมัติ จึงยังไม่สามารถบันทึกเลขไมล์ได้' };
    }

    const payload = data && typeof data === 'object' ? data : {};
    if (payload.startMile !== undefined) obj.startMile = String(payload.startMile || '').trim();
    if (payload.endMile !== undefined) obj.endMile = String(payload.endMile || '').trim();

    const sStr = String(obj.startMile || '').replace(/[^\d.]/g, '');
    const eStr = String(obj.endMile || '').replace(/[^\d.]/g, '');
    const s = sStr ? parseFloat(sStr) : NaN;
    const e = eStr ? parseFloat(eStr) : NaN;

    if (!isNaN(s) && !isNaN(e) && e < s) {
      return { success: false, message: 'เลขไมล์หลังเดินทางต้องมากกว่าหรือเท่ากับเลขไมล์ก่อนเดินทาง' };
    }

    let computedDist = payload.distance !== undefined ? String(payload.distance || '').trim() : String(obj.distance || '').trim();
    if (!isNaN(s) && !isNaN(e) && e >= s) {
      if (!computedDist || payload.startMile !== undefined || payload.endMile !== undefined) {
        computedDist = String(Math.round((e - s) * 100) / 100);
      }
    }
    obj.distance = computedDist;

    if (obj.contact && String(obj.contact).charAt(0) !== "'") {
      obj.contact = "'" + String(obj.contact);
    }
    obj.updatedAt = formatThaiSheetDateTimeGs(new Date());
    normalizeBookingDateFieldsForSheetGs(obj);

    sheet.getRange(rowIndex, 1).setNumberFormat('@');
    applyPlainTextDateFormatGs(sheet, 'Bookings', rowIndex, 1);
    writeObjectToSheetRow(sheet, rowIndex, obj, 'Bookings');
    SpreadsheetApp.flush();
    bumpDataRevisionGs();

    lock.releaseLock();
    lockHeld = false;

    const autoPdf = tryAutoGenerateType3PdfGs(id, formatBookingRecord(obj));

    return {
      success: true,
      startMile: obj.startMile || '',
      endMile: obj.endMile || '',
      distance: obj.distance || '',
      type3PdfUrl: autoPdf && autoPdf.pdfUrl ? autoPdf.pdfUrl : (obj.type3PdfUrl || ''),
      message: autoPdf && autoPdf.pdfUrl
        ? 'บันทึกเลขไมล์และอัปเดตเอกสารแบบที่ ๓ เรียบร้อยแล้ว'
        : 'บันทึกเลขไมล์เรียบร้อยแล้ว'
    };
  } catch (error) {
    Logger.log('updateDriverMileagePublic error: ' + error);
    return { success: false, message: error.message || String(error) };
  } finally {
    if (lockHeld) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function cancelBooking(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูลการจอง' };

    updateSheetCellByHeader(sheet, rowIndex, 'Bookings', 'status', 'cancelled');
    bumpDataRevisionGs();
    return { success: true, message: 'ยกเลิกการจองสำเร็จแล้ว' };
  } catch (error) {
    return { success: false, message: 'เกิดข้อผิดพลาดในการยกเลิก: ' + error.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteBooking(id, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูล' };
    sheet.deleteRow(rowIndex);
    bumpDataRevisionGs();
    return { success: true, message: 'ลบข้อมูลสำเร็จแล้ว' };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function bulkDeleteBookings(ids, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const idSet = {};
    (ids || []).forEach(function(id) { idSet[id] = true; });

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return { success: true };

    const idValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = idValues.length - 1; i >= 0; i--) {
      if (idSet[String(idValues[i][0])]) {
        sheet.deleteRow(i + 2);
      }
    }
    bumpDataRevisionGs();
    return { success: true, message: 'ลบข้อมูลที่เลือกสำเร็จแล้ว' };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function updateBookingStatus(id, status, notificationMessage, target, adminPin) {
  const lock = LockService.getScriptLock();
  let lockHeld = false;
  try {
    lock.waitLock(15000);
    lockHeld = true;

    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูลการจอง' };

    applyPlainTextDateFormatGs(sheet, 'Bookings', rowIndex, 1);
    updateSheetCellByHeader(sheet, rowIndex, 'Bookings', 'status', status);
    updateSheetCellByHeader(sheet, rowIndex, 'Bookings', 'updatedAt', formatThaiSheetDateTimeGs(new Date()));
    const obj = readSingleRowObject(sheet, rowIndex, 'Bookings');
    SpreadsheetApp.flush();
    bumpDataRevisionGs();

    lock.releaseLock();
    lockHeld = false;

    const formattedBooking = formatBookingRecord(obj);
    const autoPdf = tryAutoGenerateType3PdfGs(id, formattedBooking);

    if (notificationMessage) {
      try {
        const appUrlForLine = getClientAppBaseUrlGs();
        const lineActionUrl = appUrlForLine
          ? appUrlForLine + (status === 'approved' ? '?view=driver-trip&bookingId=' : '?bookingId=') + encodeURIComponent(id)
          : '';
        const bookingForFlex = Object.assign({}, formattedBooking, {
          type3PdfUrl: autoPdf && autoPdf.pdfUrl ? autoPdf.pdfUrl : formattedBooking.type3PdfUrl
        });
        const lineFlex = buildLineFlexMessageGs(
          bookingForFlex,
          status === 'rejected' ? 'rejected' : 'approved',
          { actionUrl: lineActionUrl }
        );
        sendNotificationInternal(notificationMessage, target || 'line', null, false, { flexMessage: lineFlex });
      } catch (notifyErr) {
        Logger.log('updateBookingStatus notify warning: ' + notifyErr);
      }
    }

    // ส่งอีเมลแจ้งผลการพิจารณาถึงผู้ขอใช้รถอัตโนมัติ (เมื่ออนุมัติหรือไม่อนุมัติ)
    let emailSent = false;
    let emailNote = '';
    try {
      if (status === 'approved' || status === 'rejected') {
        const emailRes = sendRequesterStatusEmailGs(formattedBooking, status, {
          type3PdfUrl: autoPdf && autoPdf.pdfUrl ? autoPdf.pdfUrl : formattedBooking.type3PdfUrl
        });
        emailSent = Boolean(emailRes && emailRes.sent);
        if (!emailSent) {
          emailNote = (emailRes && (emailRes.error || emailRes.reason)) || '';
        }
      }
    } catch (emailErr) {
      emailNote = String(emailErr && emailErr.message ? emailErr.message : emailErr);
      Logger.log('updateBookingStatus email warning: ' + emailNote);
    }
    return {
      success: true,
      message: 'อัปเดตสถานะการจองสำเร็จ',
      emailSent: emailSent,
      emailRecipient: formattedBooking.userEmail || '',
      emailNote: emailNote
    };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    if (lockHeld) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function assignDriver(id, driverId, driverName, notificationMessage, target, adminPin) {
  const lock = LockService.getScriptLock();
  let lockHeld = false;
  try {
    lock.waitLock(15000);
    lockHeld = true;

    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูลการจอง' };

    const obj = readSingleRowObject(sheet, rowIndex, 'Bookings');

    const conflict = findConflictingDriverBookingGs(driverId, driverName, obj.start, obj.end, id);
    if (conflict) {
      return {
        success: false,
        error: 'driver_unavailable',
        message: formatDriverConflictMessageGs(driverName, conflict)
      };
    }

    obj.driverId = driverId;
    obj.driverName = driverName;
    obj.status = 'approved';
    if (obj.contact && String(obj.contact).charAt(0) !== "'") {
      obj.contact = "'" + String(obj.contact);
    }
    obj.updatedAt = formatThaiSheetDateTimeGs(new Date());
    normalizeBookingDateFieldsForSheetGs(obj);

    sheet.getRange(rowIndex, 1).setNumberFormat('@');
    applyPlainTextDateFormatGs(sheet, 'Bookings', rowIndex, 1);
    writeObjectToSheetRow(sheet, rowIndex, obj, 'Bookings');
    SpreadsheetApp.flush();
    bumpDataRevisionGs();

    lock.releaseLock();
    lockHeld = false;

    const formattedBooking = formatBookingRecord(obj);
    const autoPdf = tryAutoGenerateType3PdfGs(id, formattedBooking);
    const assignedDriverPhone = resolveDriverPhoneGs(driverId, driverName);
    const resolvedPdfUrl = autoPdf && autoPdf.pdfUrl ? autoPdf.pdfUrl : formattedBooking.type3PdfUrl;

    // ระบบแจ้งเตือนที่ 2: แจ้งข้อมูลสมบูรณ์เข้ากลุ่มไลน์แบบ Flex Message เพื่อให้คนขับได้ทราบ
    try {
      const appUrlForLine = getClientAppBaseUrlGs();
      const lineActionUrl = appUrlForLine ? appUrlForLine + '?view=driver-trip&bookingId=' + encodeURIComponent(id) : '';
      const bookingForFlex = Object.assign({}, formattedBooking, {
        driverName: driverName,
        driverPhone: assignedDriverPhone,
        type3PdfUrl: resolvedPdfUrl
      });
      const lineFlex = buildLineFlexMessageGs(bookingForFlex, 'assigned', { actionUrl: lineActionUrl });
      const fallbackText = notificationMessage || (
        '🚖 มอบหมายพนักงานขับรถเรียบร้อยแล้ว!\n' +
        'ผู้ขอใช้รถ: ' + formattedBooking.requester + ' (' + formattedBooking.contact + ')\n' +
        'รถที่ใช้: ' + formattedBooking.vehicles + '\n' +
        'จุดหมาย: ' + formattedBooking.destination + '\n' +
        'พนักงานขับรถ: ' + driverName + (assignedDriverPhone ? ' (' + assignedDriverPhone + ')' : '')
      );
      sendNotificationInternal(fallbackText, target || 'line', null, false, { flexMessage: lineFlex });
    } catch (notifyErr) {
      Logger.log('assignDriver notify warning: ' + notifyErr);
    }

    // ส่งอีเมลแจ้งอนุมัติพร้อมชื่อ/เบอร์โทรพนักงานขับรถให้ผู้ขอใช้รถอัตโนมัติ
    let emailSent = false;
    let emailNote = '';
    try {
      const emailRes = sendRequesterStatusEmailGs(formattedBooking, 'assigned', {
        driverPhone: assignedDriverPhone,
        type3PdfUrl: resolvedPdfUrl
      });
      emailSent = Boolean(emailRes && emailRes.sent);
      if (!emailSent) {
        emailNote = (emailRes && (emailRes.error || emailRes.reason)) || '';
      }
    } catch (emailErr) {
      emailNote = String(emailErr && emailErr.message ? emailErr.message : emailErr);
      Logger.log('assignDriver email warning: ' + emailNote);
    }

    return {
      success: true,
      message: 'มอบหมายพนักงานขับรถสำเร็จ',
      emailSent: emailSent,
      emailRecipient: formattedBooking.userEmail || '',
      emailNote: emailNote,
      type3PdfUrl: resolvedPdfUrl || ''
    };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    if (lockHeld) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

// ============================================================================
// DRIVERS API
// ============================================================================

function fetchDrivers() {
  const raw = readSheetObjects(SHEET_NAMES.DRIVERS);
  const allRatings = readSheetObjects(SHEET_NAMES.DRIVER_RATINGS);

  const ratingsByDriver = {};
  allRatings.forEach(function(r) {
    const dId = String(r.driverId || '');
    if (!dId) return;
    if (!ratingsByDriver[dId]) ratingsByDriver[dId] = [];
    ratingsByDriver[dId].push({
      id: String(r.id || ''),
      driverId: dId,
      userId: String(r.userId || ''),
      score: Number(r.score || 0),
      timestamp: toIsoStringSafe(r.timestamp),
      bookingId: String(r.bookingId || ''),
      tags: parseVehiclesField(r.tags),
      comment: String(r.comment || ''),
      raterName: String(r.raterName || '')
    });
  });

  return raw.map(function(d) {
    const id = String(d.id || '');
    const list = (ratingsByDriver[id] || []).sort(function(a, b) {
      return new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime();
    });
    const breakdown = { 5: 0, 4: 0, 3: 0, 2: 0, 1: 0 };
    const tagCounts = {};
    list.forEach(function(r) {
      const s = Math.round(r.score);
      if (breakdown[s] !== undefined) breakdown[s]++;
      (r.tags || []).forEach(function(t) {
        tagCounts[t] = (tagCounts[t] || 0) + 1;
      });
    });

    return {
      id: id,
      name: String(d.name || ''),
      phone: String(d.phone || ''),
      photo: String(d.photo || ''),
      isBackup: d.isBackup === true || String(d.isBackup).toLowerCase() === 'true',
      order: d.order !== '' && d.order !== undefined ? Number(d.order) : 999,
      vehicles: parseVehiclesField(d.vehicles),
      rating: d.rating !== '' && d.rating !== undefined ? Number(d.rating) : 0,
      ratingCount: d.ratingCount !== '' && d.ratingCount !== undefined ? Number(d.ratingCount) : 0,
      ratingBreakdown: breakdown,
      tagCounts: tagCounts,
      recentReviews: list.slice(0, 30)
    };
  }).sort(function(a, b) {
    const orderA = a.order !== undefined ? a.order : 999;
    const orderB = b.order !== undefined ? b.order : 999;
    if (orderA !== orderB) return orderA - orderB;
    return a.name.localeCompare(b.name, 'th');
  });
}

function submitDriver(data, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.DRIVERS);
    const id = Utilities.getUuid();
    const currentDrivers = fetchDrivers();

    const record = {
      id: id,
      name: data.name || '',
      phone: "'" + String(data.phone || ''),
      photo: data.photo || '',
      isBackup: Boolean(data.isBackup),
      order: currentDrivers.length,
      vehicles: data.vehicles || [],
      rating: 0,
      ratingCount: 0
    };
    sheet.appendRow(objectToRow(SHEET_NAMES.DRIVERS, record));
    bumpDataRevisionGs();
    return { success: true, message: 'เพิ่มข้อมูลพนักงานขับรถสำเร็จแล้ว', id: id };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function updateDriver(id, data, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.DRIVERS);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูลพนักงาน' };

    const existing = rowToObject(SHEET_NAMES.DRIVERS, sheet.getRange(rowIndex, 1, 1, HEADERS.Drivers.length).getValues()[0]);
    existing.name = data.name !== undefined ? data.name : existing.name;
    existing.phone = data.phone !== undefined ? "'" + String(data.phone) : existing.phone;
    existing.photo = data.photo !== undefined ? data.photo : existing.photo;
    existing.isBackup = data.isBackup !== undefined ? Boolean(data.isBackup) : existing.isBackup;
    existing.vehicles = data.vehicles !== undefined ? data.vehicles : parseVehiclesField(existing.vehicles);

    sheet.getRange(rowIndex, 1, 1, HEADERS.Drivers.length).setValues([objectToRow(SHEET_NAMES.DRIVERS, existing)]);
    bumpDataRevisionGs();
    return { success: true, message: 'แก้ไขข้อมูลพนักงานขับรถสำเร็จแล้ว' };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteDriver(id, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.DRIVERS);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูลพนักงาน' };
    sheet.deleteRow(rowIndex);
    bumpDataRevisionGs();
    return { success: true, message: 'ลบข้อมูลพนักงานขับรถสำเร็จแล้ว' };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function reorderDrivers(driverIds, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.DRIVERS);
    const orderCol = HEADERS.Drivers.indexOf('order') + 1;
    (driverIds || []).forEach(function(id, idx) {
      const rowIndex = findRowIndexById(sheet, id);
      if (rowIndex !== -1) {
        sheet.getRange(rowIndex, orderCol).setValue(idx);
      }
    });
    bumpDataRevisionGs();
    return { success: true, message: 'จัดลำดับพนักงานสำเร็จ' };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function rateDriver(driverId, score, bookingId, reviewText, tags, raterName, clientId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const safeScore = Math.max(1, Math.min(5, Math.round(Number(score || 0))));
    if (!safeScore || isNaN(safeScore)) {
      return { success: false, message: 'กรุณาเลือกคะแนน 1 - 5 ดาว' };
    }

    const userCtx = getUserContext();
    const raterUid = userCtx.email || clientId || userCtx.userId || 'guest';
    const displayRaterName = String(raterName || (userCtx.email ? userCtx.email.split('@')[0] : 'ผู้รับบริการ')).trim().slice(0, 120);
    const safeTags = Array.isArray(tags) ? tags.slice(0, 10) : [];
    const safeComment = String(reviewText || '').trim().slice(0, 1000);
    const safeBookingId = bookingId ? String(bookingId).trim() : '';

    const ratingsSheet = getOrCreateSheet(SHEET_NAMES.DRIVER_RATINGS);
    const nowThai = formatThaiSheetDateTimeGs(new Date());

    const existingRows = readSheetObjects(SHEET_NAMES.DRIVER_RATINGS);
    let existingRowIndex = -1;
    let existingId = '';

    for (let i = 0; i < existingRows.length; i++) {
      const r = existingRows[i];
      const sameDriver = String(r.driverId || '') === String(driverId);
      if (!sameDriver) continue;

      if (safeBookingId && String(r.bookingId || '') === safeBookingId) {
        existingRowIndex = i + 2;
        existingId = String(r.id);
        break;
      }
      if (!safeBookingId && !String(r.bookingId || '') && String(r.userId || '') === String(raterUid) && String(raterUid) !== 'guest') {
        existingRowIndex = i + 2;
        existingId = String(r.id);
        break;
      }
    }

    const ratingRecord = {
      id: existingId || Utilities.getUuid(),
      driverId: String(driverId),
      userId: String(raterUid),
      score: safeScore,
      timestamp: nowThai,
      bookingId: safeBookingId,
      tags: safeTags,
      comment: safeComment,
      raterName: displayRaterName
    };

    const rowValues = objectToRow(SHEET_NAMES.DRIVER_RATINGS, ratingRecord);
    if (existingRowIndex !== -1) {
      applyPlainTextDateFormatGs(ratingsSheet, 'DriverRatings', existingRowIndex, 1, HEADERS.DriverRatings);
      ratingsSheet.getRange(existingRowIndex, 1, 1, HEADERS.DriverRatings.length).setValues([rowValues]);
    } else {
      const nextRatingRow = ratingsSheet.getLastRow() + 1;
      applyPlainTextDateFormatGs(ratingsSheet, 'DriverRatings', nextRatingRow, 1, HEADERS.DriverRatings);
      ratingsSheet.getRange(nextRatingRow, 1, 1, HEADERS.DriverRatings.length).setValues([rowValues]);
    }

    const allRatings = readSheetObjects(SHEET_NAMES.DRIVER_RATINGS).filter(function(r) {
      return String(r.driverId) === String(driverId);
    });

    let total = 0;
    let count = 0;
    allRatings.forEach(function(r) {
      const s = Number(r.score || 0);
      if (s >= 1 && s <= 5) {
        total += s;
        count++;
      }
    });
    const avg = count > 0 ? Number((total / count).toFixed(2)) : safeScore;

    const driversSheet = getOrCreateSheet(SHEET_NAMES.DRIVERS);
    const driverRow = findRowIndexById(driversSheet, driverId);
    if (driverRow !== -1) {
      driversSheet.getRange(driverRow, HEADERS.Drivers.indexOf('rating') + 1).setValue(avg);
      driversSheet.getRange(driverRow, HEADERS.Drivers.indexOf('ratingCount') + 1).setValue(count);
    }

    if (safeBookingId) {
      const bookingsSheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
      const bRow = findRowIndexById(bookingsSheet, safeBookingId);
      if (bRow !== -1) {
        bookingsSheet.getRange(bRow, HEADERS.Bookings.indexOf('rating') + 1).setValue(safeScore);
        bookingsSheet.getRange(bRow, HEADERS.Bookings.indexOf('review') + 1).setValue(safeComment);
        bookingsSheet.getRange(bRow, HEADERS.Bookings.indexOf('ratingTags') + 1).setValue(JSON.stringify(safeTags));
        const reviewCol = HEADERS.Bookings.indexOf('reviewAt') + 1;
        bookingsSheet.getRange(bRow, reviewCol).setNumberFormat('@').setValue(nowThai);
      }
    }

    bumpDataRevisionGs();
    return {
      success: true,
      message: 'บันทึกผลการประเมินความพึงพอใจสำเร็จ',
      rating: avg,
      ratingCount: count
    };
  } catch (error) {
    return { success: false, message: 'เกิดข้อผิดพลาดในการให้คะแนน: ' + error.message };
  } finally {
    lock.releaseLock();
  }
}

function fetchDriverRatings(driverId) {
  const cleanId = String(driverId || '').trim();
  if (!cleanId) return [];
  const raw = readSheetObjects(SHEET_NAMES.DRIVER_RATINGS);
  return raw
    .filter(function(r) { return String(r.driverId || '') === cleanId; })
    .map(function(r) {
      return {
        id: String(r.id || ''),
        driverId: cleanId,
        userId: String(r.userId || ''),
        score: Number(r.score || 0),
        timestamp: toIsoStringSafe(r.timestamp),
        bookingId: String(r.bookingId || ''),
        tags: parseVehiclesField(r.tags),
        comment: String(r.comment || ''),
        raterName: String(r.raterName || '')
      };
    })
    .sort(function(a, b) {
      return new Date(b.timestamp).getTime() - new Date(a.timestamp).getTime();
    })
    .slice(0, 50);
}

// ============================================================================
// POSITION & CENTRAL VEHICLES (แบบ ๑, แบบ ๒) & MAINTENANCE LOGS
// ============================================================================

function fetchPositionVehicles() {
  return readSheetObjects(SHEET_NAMES.POSITION_VEHICLES);
}

function submitPositionVehicle(data, adminPin) {
  return genericInsert(SHEET_NAMES.POSITION_VEHICLES, 'PositionVehicles', data, adminPin);
}

function updatePositionVehicle(id, data, adminPin) {
  return genericUpdate(SHEET_NAMES.POSITION_VEHICLES, 'PositionVehicles', id, data, adminPin);
}

function deletePositionVehicle(id, adminPin) {
  return genericDelete(SHEET_NAMES.POSITION_VEHICLES, id, adminPin);
}

function fetchCentralVehicles() {
  return readSheetObjects(SHEET_NAMES.CENTRAL_VEHICLES);
}

function submitCentralVehicle(data, adminPin) {
  return genericInsert(SHEET_NAMES.CENTRAL_VEHICLES, 'CentralVehicles', data, adminPin);
}

function updateCentralVehicle(id, data, adminPin) {
  return genericUpdate(SHEET_NAMES.CENTRAL_VEHICLES, 'CentralVehicles', id, data, adminPin);
}

function deleteCentralVehicle(id, adminPin) {
  return genericDelete(SHEET_NAMES.CENTRAL_VEHICLES, id, adminPin);
}

function fetchMaintenanceLogs() {
  const raw = readSheetObjects(SHEET_NAMES.MAINTENANCE_LOGS);
  return raw.map(function(l) {
    return {
      id: String(l.id || ''),
      vehicleId: String(l.vehicleId || ''),
      vehicleName: String(l.vehicleName || ''),
      serviceDate: toIsoStringSafe(l.serviceDate),
      mileage: Number(l.mileage || 0),
      description: String(l.description || ''),
      cost: l.cost !== '' && l.cost !== undefined ? Number(l.cost) : undefined,
      provider: String(l.provider || ''),
      timestamp: toIsoStringSafe(l.timestamp)
    };
  }).sort(function(a, b) {
    return new Date(b.serviceDate).getTime() - new Date(a.serviceDate).getTime();
  });
}

function submitMaintenanceLog(data, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(SHEET_NAMES.MAINTENANCE_LOGS);
    const id = Utilities.getUuid();
    const record = {
      id: id,
      vehicleId: data.vehicleId || '',
      vehicleName: data.vehicleName || '',
      serviceDate: formatThaiSheetDateOnlyGs(data.serviceDate),
      mileage: Number(data.mileage || 0),
      description: data.description || '',
      cost: data.cost !== undefined && data.cost !== '' ? Number(data.cost) : '',
      provider: data.provider || '',
      timestamp: formatThaiSheetDateTimeGs(new Date())
    };
    const nextMaintRow = sheet.getLastRow() + 1;
    applyPlainTextDateFormatGs(sheet, 'MaintenanceLogs', nextMaintRow, 1, HEADERS.MaintenanceLogs);
    sheet.getRange(nextMaintRow, 1, 1, HEADERS.MaintenanceLogs.length).setValues([objectToRow(SHEET_NAMES.MAINTENANCE_LOGS, record)]);
    bumpDataRevisionGs();
    return { success: true, message: 'บันทึกประวัติการบำรุงรักษาสำเร็จ', id: id };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteMaintenanceLog(id, adminPin) {
  return genericDelete(SHEET_NAMES.MAINTENANCE_LOGS, id, adminPin);
}

function genericInsert(sheetName, headerKey, data, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(sheetName);
    const id = Utilities.getUuid();
    const record = Object.assign({}, data, { id: id });
    sheet.appendRow(objectToRow(headerKey, record));
    bumpDataRevisionGs();
    return { success: true, message: 'เพิ่มข้อมูลสำเร็จ', id: id };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function genericUpdate(sheetName, headerKey, id, data, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(sheetName);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูล' };

    const existing = readSingleRowObject(sheet, rowIndex, headerKey);
    const updated = Object.assign({}, existing, data, { id: id });
    writeObjectToSheetRow(sheet, rowIndex, updated, headerKey);
    bumpDataRevisionGs();
    return { success: true, message: 'แก้ไขข้อมูลสำเร็จ' };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function genericDelete(sheetName, id, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const sheet = getOrCreateSheet(sheetName);
    const rowIndex = findRowIndexById(sheet, id);
    if (rowIndex === -1) return { success: false, message: 'ไม่พบข้อมูล' };
    sheet.deleteRow(rowIndex);
    bumpDataRevisionGs();
    return { success: true, message: 'ลบข้อมูลสำเร็จ' };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// NOTIFICATION SETTINGS & DELIVERY (TELEGRAM + LINE)
// ============================================================================

function getNotificationSettings(adminPin) {
  requireAdmin(adminPin);
  const map = getSettingsMap(true);
  return {
    lineToken: String(map.lineToken || ''),
    lineGroupId: String(map.lineGroupId || ''),
    lineAltText: String(map.lineAltText || ''),
    telegramBotToken: String(map.telegramBotToken || ''),
    telegramChatId: String(map.telegramChatId || ''),
    enableLine: String(map.enableLine).toLowerCase() === 'true',
    enableTelegram: String(map.enableTelegram).toLowerCase() === 'true',
    enableRequesterEmail: String(map.enableRequesterEmail !== undefined ? map.enableRequesterEmail : 'true').toLowerCase() !== 'false',
    adminPin: String(map.adminPin || DEFAULT_ADMIN_PIN),
    type3SlideTemplateId: String(map.type3SlideTemplateId || ''),
    type3PdfFolderId: extractDriveFolderIdGs(map.type3PdfFolderId) || DEFAULT_TYPE3_PDF_FOLDER_ID,
    autoGenerateType3Pdf: String(map.autoGenerateType3Pdf !== undefined ? map.autoGenerateType3Pdf : 'true').toLowerCase() !== 'false'
  };
}

function normalizeTelegramBotTokenGs(rawToken) {
  return String(rawToken || '').trim().replace(/^bot(?=\d+:)/i, '');
}

function writeSettingsMapRowsGs(sheet, mapObj) {
  let keyCol = 1;
  let valCol = 2;
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 2);

  if (lastRow === 0) {
    sheet.getRange(1, 1).setValue('key');
    sheet.getRange(1, 2).setValue('value');
    try {
      sheet.getRange(1, 1, 1, 2)
        .setBackground('#0f172a')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
      sheet.setFrozenRows(1);
    } catch (e) {}
  } else {
    const headerRow = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function(h) {
      return String(h || '').trim().toLowerCase();
    });
    const foundKeyIdx = headerRow.indexOf('key');
    const foundValIdx = headerRow.indexOf('value');
    if (foundKeyIdx !== -1 && foundValIdx !== -1) {
      keyCol = foundKeyIdx + 1;
      valCol = foundValIdx + 1;
    } else if (!headerRow[0] && !headerRow[1]) {
      sheet.getRange(1, 1).setValue('key');
      sheet.getRange(1, 2).setValue('value');
    }
  }

  const existingRowCount = Math.max(sheet.getLastRow() - 1, 0);
  const keyToRow = {};
  if (existingRowCount > 0) {
    const existingKeys = sheet.getRange(2, keyCol, existingRowCount, 1).getDisplayValues();
    for (let i = 0; i < existingKeys.length; i++) {
      const k = String(existingKeys[i][0] || '').trim();
      if (k && !keyToRow[k]) {
        keyToRow[k] = i + 2;
      }
    }
  }

  let nextRow = Math.max(sheet.getLastRow(), 1) + 1;
  Object.keys(mapObj).forEach(function(rawKey) {
    const k = String(rawKey || '').trim();
    if (!k) return;
    const valStr = mapObj[rawKey] === undefined || mapObj[rawKey] === null ? '' : String(mapObj[rawKey]);
    const targetRow = keyToRow[k];

    if (targetRow) {
      const vCell = sheet.getRange(targetRow, valCol);
      try { vCell.setNumberFormat('@'); } catch (e) {}
      vCell.setValue(valStr);
    } else {
      const kCell = sheet.getRange(nextRow, keyCol);
      const vCell = sheet.getRange(nextRow, valCol);
      try { kCell.setNumberFormat('@'); } catch (e) {}
      try { vCell.setNumberFormat('@'); } catch (e) {}
      kCell.setValue(k);
      vCell.setValue(valStr);
      keyToRow[k] = nextRow;
      nextRow++;
    }
  });

  SpreadsheetApp.flush();
  _EXEC_CACHE.settingsMap = null;
}

function saveNotificationSettings(config, adminPin) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const cfg = config || {};
    const sheet = getOrCreateSheet(SHEET_NAMES.SETTINGS);
    const existing = getSettingsMap(true);

    const updated = Object.assign({}, existing, {
      lineToken: String(cfg.lineToken || '').trim(),
      lineGroupId: String(cfg.lineGroupId || '').trim(),
      lineAltText: cfg.lineAltText !== undefined ? String(cfg.lineAltText || '').trim().slice(0, 120) : String(existing.lineAltText || ''),
      telegramBotToken: normalizeTelegramBotTokenGs(cfg.telegramBotToken),
      telegramChatId: String(cfg.telegramChatId || '').trim(),
      enableLine: cfg.enableLine ? 'true' : 'false',
      enableTelegram: cfg.enableTelegram ? 'true' : 'false',
      enableRequesterEmail: cfg.enableRequesterEmail !== undefined ? (cfg.enableRequesterEmail ? 'true' : 'false') : String(existing.enableRequesterEmail !== undefined ? existing.enableRequesterEmail : 'true'),
      adminPin: String(cfg.adminPin || existing.adminPin || DEFAULT_ADMIN_PIN).trim(),
      type3SlideTemplateId: cfg.type3SlideTemplateId !== undefined ? String(cfg.type3SlideTemplateId || '').trim() : String(existing.type3SlideTemplateId || ''),
      type3PdfFolderId: cfg.type3PdfFolderId !== undefined ? (extractDriveFolderIdGs(cfg.type3PdfFolderId) || DEFAULT_TYPE3_PDF_FOLDER_ID) : (extractDriveFolderIdGs(existing.type3PdfFolderId) || DEFAULT_TYPE3_PDF_FOLDER_ID),
      autoGenerateType3Pdf: cfg.autoGenerateType3Pdf !== undefined ? (cfg.autoGenerateType3Pdf ? 'true' : 'false') : String(existing.autoGenerateType3Pdf !== undefined ? existing.autoGenerateType3Pdf : 'true')
    });

    writeSettingsMapRowsGs(sheet, updated);
    bumpDataRevisionGs();
    return {
      success: true,
      message: 'บันทึกการตั้งค่าสำเร็จ',
      settings: getNotificationSettings(adminPin)
    };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function formatThaiFullDateAndTimeGs(val) {
  if (!val) return { dateStr: '-', timeStr: '-' };
  try {
    const d = parseDateGs(val);
    if (!d) return { dateStr: String(val), timeStr: '-' };
    const day = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'd'));
    const monthIdx = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'M')) - 1;
    const beYear = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy')) + 543;
    const hm = Utilities.formatDate(d, 'Asia/Bangkok', 'HH.mm');
    return {
      dateStr: day + ' ' + (THAI_MONTHS_FULL_GS[monthIdx] || '') + ' ' + beYear,
      timeStr: hm + ' น.'
    };
  } catch (e) {
    return { dateStr: String(val), timeStr: '-' };
  }
}

function getVehicleEmojiGs(vehicleName) {
  const s = String(vehicleName || '').trim();
  const vehicleEmojis = {
    'รถตู้ (เก่า)': '🚐',
    'รถตู้ (ใหม่)': '🚐',
    'รถกระบะ': '🛻',
    'รถบัส': '🚌',
    'รถ 6 ล้อ': '🚚'
  };
  if (vehicleEmojis[s]) return vehicleEmojis[s];
  if (s.indexOf('ตู้') !== -1) return '🚐';
  if (s.indexOf('กระบะ') !== -1) return '🛻';
  if (s.indexOf('บัส') !== -1) return '🚌';
  if (s.indexOf('6 ล้อ') !== -1) return '🚚';
  return '🚗';
}

function buildVehicleListBoxesGs(vehiclesStr) {
  const items = String(vehiclesStr || '')
    .split(',')
    .map(function(v) { return v.trim(); })
    .filter(Boolean);
  const safeItems = items.length > 0 ? items : ['-'];
  return safeItems.map(function(v) {
    return {
      type: 'box',
      layout: 'baseline',
      contents: [
        {
          type: 'text',
          text: getVehicleEmojiGs(v),
          size: 'sm',
          margin: 'md'
        },
        {
          type: 'text',
          text: v,
          size: 'sm',
          color: '#555555',
          margin: 'md',
          flex: 0,
          wrap: true
        }
      ]
    };
  });
}

function makeFlexDetailRowGs(label, value, valueColor, valueWeight, margin) {
  const row = {
    type: 'box',
    layout: 'baseline',
    spacing: 'md',
    contents: [
      {
        type: 'text',
        text: label,
        color: '#aaaaaa',
        size: 'sm',
        flex: 3
      },
      {
        type: 'text',
        text: value || '-',
        wrap: true,
        color: valueColor || '#666666',
        size: 'md',
        weight: valueWeight || 'regular',
        flex: 5
      }
    ]
  };
  if (margin) {
    row.margin = margin;
  }
  return row;
}

function buildLineFlexMessageGs(booking, eventType, extra) {
  const b = booking || {};
  const evt = eventType || 'submitted';
  const opts = extra || {};

  let headerColor = '#B22222';
  let headerTitle = 'แจ้งเตือนการขอใช้รถ';
  if (evt === 'rejected') {
    headerColor = '#475569';
    headerTitle = 'ไม่อนุมัติการขอใช้รถ';
  } else if (evt === 'approved') {
    headerColor = '#B22222';
    headerTitle = 'อนุมัติการขอใช้รถแล้ว';
  } else if (evt === 'assigned') {
    headerColor = '#B22222';
    headerTitle = 'อนุมัติและมอบหมาย พขร.';
  } else if (evt === 'test') {
    headerColor = '#B22222';
    headerTitle = 'ทดสอบแจ้งเตือนการขอใช้รถ';
  }

  const startFmt = formatThaiFullDateAndTimeGs(b.start);
  const endFmt = formatThaiFullDateAndTimeGs(b.end);
  const appUrl = opts.actionUrl || ScriptApp.getService().getUrl() || '';
  const hasValidUri = /^https?:\/\/[^\s]+$/i.test(String(appUrl || '').trim());

  const rawRequester = String(b.requester || '').trim();
  const posSuffix = b.requesterPos ? ' (' + String(b.requesterPos).trim() + ')' : '';
  const requesterText = (posSuffix && rawRequester.slice(-posSuffix.length) === posSuffix
    ? rawRequester.slice(0, rawRequester.length - posSuffix.length).trim()
    : rawRequester) || '-';
  const cleanPhone = String(b.contact || '').replace(/^'/, '').trim() || '-';
  const vehicleList = buildVehicleListBoxesGs(b.vehicles);

  const detailContents = [
    makeFlexDetailRowGs('ผู้ขอใช้', requesterText, '#0000FF'),
    makeFlexDetailRowGs('เบอร์โทร', cleanPhone, '#0000FF'),
    {
      type: 'separator',
      margin: 'sm'
    },
    {
      type: 'text',
      text: 'รายละเอียดการขอใช้รถ',
      weight: 'bold',
      size: 'md',
      margin: 'sm'
    },
    {
      type: 'box',
      layout: 'vertical',
      margin: 'xs',
      spacing: 'xs',
      contents: vehicleList
    },
    makeFlexDetailRowGs('วัตถุประสงค์', b.purpose || '-', null, null, 'sm'),
    makeFlexDetailRowGs('ต้นทาง', b.origin || '-'),
    makeFlexDetailRowGs('ปลายทาง', b.destination || '-')
  ];

  if (b.driverName) {
    const driverText = String(b.driverName) + (b.driverPhone ? ' (' + b.driverPhone + ')' : '');
    detailContents.push(makeFlexDetailRowGs('พนักงานขับรถ', driverText, '#2E7D32', 'bold'));
  }

  detailContents.push(
    {
      type: 'separator',
      margin: 'sm'
    },
    {
      type: 'box',
      layout: 'vertical',
      margin: 'sm',
      contents: [
        {
          type: 'text',
          text: 'วันที่และเวลา',
          weight: 'bold',
          size: 'md'
        },
        {
          type: 'box',
          layout: 'horizontal',
          contents: [
            {
              type: 'text',
              text: '🗓️ ไป',
              size: 'md',
              color: '#555555',
              flex: 2
            },
            {
              type: 'box',
              layout: 'vertical',
              flex: 4,
              contents: [
                {
                  type: 'text',
                  text: startFmt.dateStr,
                  size: 'md',
                  color: '#111111',
                  align: 'end',
                  wrap: true
                },
                {
                  type: 'text',
                  text: startFmt.timeStr,
                  size: 'md',
                  color: '#111111',
                  align: 'end'
                }
              ]
            }
          ],
          margin: 'xs'
        },
        {
          type: 'box',
          layout: 'horizontal',
          contents: [
            {
              type: 'text',
              text: '🗓️ กลับ',
              size: 'md',
              color: '#555555',
              flex: 2
            },
            {
              type: 'box',
              layout: 'vertical',
              flex: 4,
              contents: [
                {
                  type: 'text',
                  text: endFmt.dateStr,
                  size: 'md',
                  color: '#111111',
                  align: 'end',
                  wrap: true
                },
                {
                  type: 'text',
                  text: endFmt.timeStr,
                  size: 'md',
                  color: '#111111',
                  align: 'end'
                }
              ]
            }
          ],
          margin: 'xs'
        }
      ]
    }
  );

  const footerButtons = [];
  if (hasValidUri) {
    footerButtons.push({
      type: 'button',
      style: 'primary',
      height: 'sm',
      action: {
        type: 'uri',
        label: evt === 'rejected' ? 'ดูรายละเอียดเพิ่มเติม' : 'กรอกเลขไมล์รถ',
        uri: String(appUrl).trim()
      },
      color: headerColor
    });
  }

  const bubble = {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box',
      layout: 'vertical',
      contents: [
        {
          type: 'box',
          layout: 'horizontal',
          contents: [
            {
              type: 'image',
              url: 'https://img2.imgbiz.com/imgbiz/logo-design.png',
              size: 'xxs',
              aspectRatio: '1:1',
              flex: 0
            },
            {
              type: 'text',
              text: headerTitle,
              color: '#ffffff',
              size: 'lg',
              flex: 4,
              weight: 'bold',
              align: 'center',
              wrap: true
            }
          ]
        }
      ],
      paddingTop: '14px',
      paddingBottom: '12px',
      paddingStart: '14px',
      paddingEnd: '14px',
      backgroundColor: headerColor,
      spacing: 'sm'
    },
    hero: {
      type: 'box',
      layout: 'vertical',
      contents: [
        {
          type: 'text',
          text: 'โรงเรียนเฉลิมพระเกียรติสมเด็จพระศรีนครินทร์ ยะลา',
          color: headerColor,
          size: 'sm',
          wrap: true,
          align: 'center'
        }
      ],
      paddingTop: '8px',
      paddingBottom: '2px',
      paddingStart: '12px',
      paddingEnd: '12px'
    },
    body: {
      type: 'box',
      layout: 'vertical',
      paddingTop: '8px',
      paddingBottom: '8px',
      paddingStart: '16px',
      paddingEnd: '16px',
      contents: [
        {
          type: 'box',
          layout: 'vertical',
          spacing: 'sm',
          contents: detailContents
        }
      ]
    }
  };

  if (footerButtons.length > 0) {
    bubble.footer = {
      type: 'box',
      layout: 'vertical',
      spacing: 'sm',
      paddingTop: '4px',
      paddingBottom: '12px',
      paddingStart: '16px',
      paddingEnd: '16px',
      contents: footerButtons,
      flex: 0
    };
  }

  const settingsMapForFlex = getSettingsMap();
  const rawCustomAlt = opts.altText !== undefined
    ? String(opts.altText || '').trim()
    : String(settingsMapForFlex.lineAltText || '').trim();
  const defaultShortAltMap = {
    submitted: 'มีคำขอใช้รถใหม่',
    approved: 'อนุมัติคำขอใช้รถแล้ว',
    assigned: 'อนุมัติและมอบหมาย พขร.',
    rejected: 'ไม่อนุมัติการขอใช้รถ',
    test: 'มีคำขอใช้รถใหม่'
  };
  const resolvedAltText = (rawCustomAlt || defaultShortAltMap[evt] || 'มีคำขอใช้รถใหม่')
    .replace(/\{\{requester\}\}/g, requesterText)
    .replace(/\{\{vehicles\}\}/g, String(b.vehicles || '-'))
    .replace(/\{\{destination\}\}/g, String(b.destination || '-'))
    .replace(/\{\{id\}\}/g, String(b.id || '-'))
    .slice(0, 400);

  return {
    type: 'flex',
    altText: resolvedAltText,
    contents: bubble
  };
}

function sendTestNotification(message, target, adminPin, overrideConfig, extra) {
  try {
    requireAdmin(adminPin);
    const opts = Object.assign({}, extra || {});
    const appUrl = getClientAppBaseUrlGs();
    if ((!opts.buttons || opts.buttons.length === 0) && target === 'telegram') {
      if (/^https:\/\//i.test(appUrl)) {
        opts.buttons = [{ text: '🌐 เปิดระบบขอใช้รถ', url: appUrl }];
      }
    }
    if (!opts.flexMessage && target === 'line') {
      const now = new Date();
      const later = new Date(now.getTime() + 3.5 * 3600 * 1000);
      const testTripUrl = appUrl ? appUrl + '?view=driver-trip' : '';
      const overrideAlt = overrideConfig && typeof overrideConfig === 'object' && overrideConfig.lineAltText !== undefined
        ? String(overrideConfig.lineAltText || '').trim()
        : undefined;
      opts.flexMessage = buildLineFlexMessageGs({
        id: 'TEST/2569',
        requester: 'ผู้ทดสอบระบบ (ตัวอย่าง)',
        contact: '0812345678',
        vehicles: 'รถกระบะ',
        purpose: 'ทดสอบส่งแจ้งเตือนแบบ Flex Message',
        origin: 'รร.เฉลิมพระเกียรติฯยะลา',
        destination: 'รร.นิบงชนูปถัมภ์',
        start: now,
        end: later
      }, 'assigned', { actionUrl: testTripUrl, altText: overrideAlt });
    }
    return sendNotificationInternal(message, target, overrideConfig, true, opts);
  } catch (error) {
    return { success: false, error: error.message };
  }
}

function sendNotificationInternal(message, target, overrideConfig, isTest, extra) {
  const map = overrideConfig && typeof overrideConfig === 'object' ? overrideConfig : getSettingsMap(true);
  const telegramBotToken = normalizeTelegramBotTokenGs(map.telegramBotToken);
  const telegramChatId = String(map.telegramChatId || '').trim();
  const lineToken = String(map.lineToken || '').trim();
  const lineGroupId = String(map.lineGroupId || '').trim();

  const enableTelegram = (String(map.enableTelegram).toLowerCase() === 'true' || map.enableTelegram === true) || Boolean(isTest && target === 'telegram');
  const enableLine = (String(map.enableLine).toLowerCase() === 'true' || map.enableLine === true) || Boolean(isTest && target === 'line');
  const results = [];

  const rawButtons = extra && Array.isArray(extra.buttons) ? extra.buttons : [];
  const validButtons = rawButtons
    .filter(function(b) {
      return b && typeof b.text === 'string' && typeof b.url === 'string' && /^https:\/\/[^\s]+$/i.test(b.url.trim());
    })
    .map(function(b) {
      return [{ text: b.text.trim(), url: b.url.trim() }];
    });

  // 1. Telegram Bot API
  if ((!target || target === 'telegram') && enableTelegram && telegramBotToken && telegramChatId) {
    try {
      const tgUrl = 'https://api.telegram.org/bot' + telegramBotToken + '/sendMessage';
      const tgPayload = {
        chat_id: telegramChatId,
        text: message,
        parse_mode: 'HTML',
        disable_web_page_preview: true
      };
      if (validButtons.length > 0) {
        tgPayload.reply_markup = { inline_keyboard: validButtons };
      }
      const tgRes = UrlFetchApp.fetch(tgUrl, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(tgPayload),
        muteHttpExceptions: true
      });
      const code = tgRes.getResponseCode();
      const rawBody = tgRes.getContentText() || '{}';
      let tgJson = {};
      try {
        tgJson = JSON.parse(rawBody);
      } catch (parseErr) {
        tgJson = {};
      }
      const tgOk = code === 200 && tgJson.ok !== false;
      results.push({
        service: 'telegram',
        success: tgOk,
        status: code,
        error: tgOk ? '' : (tgJson.description || ('Telegram HTTP ' + code)),
        data: tgJson
      });
    } catch (e) {
      results.push({ service: 'telegram', success: false, error: String(e) });
    }
  }

  // 2. LINE (รองรับ Flex Message ผ่าน LINE Messaging API และ fallback LINE Notify)
  if ((!target || target === 'line') && enableLine && lineToken) {
    const plainMessage = String(message).replace(/<[^>]+>/g, '');
    const flexMsg = extra && extra.flexMessage && extra.flexMessage.type === 'flex' && extra.flexMessage.contents
      ? extra.flexMessage
      : null;
    try {
      if (lineGroupId) {
        // LINE Messaging API (Push Message)
        const lineMsgUrl = 'https://api.line.me/v2/bot/message/push';
        const lineMessages = flexMsg ? [flexMsg] : [{ type: 'text', text: plainMessage }];
        const lineRes = UrlFetchApp.fetch(lineMsgUrl, {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + lineToken },
          payload: JSON.stringify({
            to: lineGroupId,
            messages: lineMessages
          }),
          muteHttpExceptions: true
        });
        const code = lineRes.getResponseCode();
        const lineOk = code === 200;
        let lineErr = '';
        if (!lineOk) {
          const rawErr = lineRes.getContentText() || '';
          try {
            const parsedErr = JSON.parse(rawErr);
            lineErr = parsedErr.message || rawErr;
            if (Array.isArray(parsedErr.details) && parsedErr.details.length > 0) {
              lineErr += ' (' + parsedErr.details.map(function(d) { return d.message || d.property; }).join(', ') + ')';
            }
          } catch (e2) {
            lineErr = rawErr;
          }
        }
        results.push({
          service: 'line',
          success: lineOk,
          status: code,
          error: lineOk ? '' : (lineErr || ('LINE Messaging API HTTP ' + code))
        });
      } else {
        results.push({
          service: 'line',
          success: false,
          error: 'กรุณากรอก LINE Group ID (C...) หรือ User ID (U...) เพื่อส่ง Flex Message ผ่าน LINE Messaging API (บริการ LINE Notify เดิมยุติให้บริการแล้ว)'
        });
      }
    } catch (e) {
      results.push({ service: 'line', success: false, error: String(e) });
    }
  }

  if (results.length === 0) {
    return {
      success: false,
      error: target === 'telegram'
        ? 'กรุณากรอก Bot Token และ Chat ID และเปิดใช้งาน Telegram ก่อนส่ง'
        : target === 'line'
          ? 'กรุณากรอก Line Token และเปิดใช้งาน LINE ก่อนส่ง'
          : 'ยังไม่ได้เปิดใช้งานหรือยังไม่ได้กรอกข้อมูลการแจ้งเตือน',
      results: results
    };
  }

  const relevantResults = target ? results.filter(function(r) { return r.service === target; }) : results;
  const anySuccess = relevantResults.some(function(r) { return r.success; });
  const firstFailed = relevantResults.find(function(r) { return !r.success; });
  return {
    success: anySuccess,
    error: anySuccess ? '' : ((firstFailed && firstFailed.error) || 'ไม่สามารถส่งข้อความได้'),
    results: results
  };
}

// ============================================================================
// UTILITIES
// ============================================================================

function findRowIndexById(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(id).trim()) {
      return i + 2;
    }
  }
  return -1;
}

function rowToObject(headerKey, row) {
  const headers = HEADERS[headerKey];
  const obj = {};
  for (let i = 0; i < headers.length; i++) {
    let val = row[i];
    if (val instanceof Date) val = val.toISOString();
    obj[headers[i]] = val;
  }
  return obj;
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function sanitizeEmailInputGs(email) {
  const clean = String(email || '').replace(/[\r\n]/g, '').trim();
  if (!clean || clean.length > 254) return '';
  if (!/^[a-zA-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-zA-Z0-9-]+(?:\.[a-zA-Z0-9-]+)+$/.test(clean)) {
    return '';
  }
  return clean;
}

function sanitizeHttpUrlGs(rawUrl) {
  const val = String(rawUrl || '').trim();
  if (!val) return '';
  if (/^https?:\/\/[^\s"'<>]+$/i.test(val)) return val;
  return '';
}

function resolveDriverPhoneGs(driverId, driverName) {
  try {
    const drivers = readSheetObjects(SHEET_NAMES.DRIVERS);
    for (let i = 0; i < drivers.length; i++) {
      const d = drivers[i];
      if (driverId && String(d.id || '') === String(driverId)) {
        return String(d.phone || '').replace(/^'/, '').trim();
      }
      if (driverName && String(d.name || '') === String(driverName)) {
        return String(d.phone || '').replace(/^'/, '').trim();
      }
    }
  } catch (e) {
    Logger.log('resolveDriverPhoneGs warning: ' + e);
  }
  return '';
}

function formatThaiDateTimeForEmailGs(val) {
  if (!val) return '-';
  try {
    const d = parseDateGs(val);
    if (!d) return String(val);
    const day = Utilities.formatDate(d, 'Asia/Bangkok', 'd');
    const monthIdx = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'M')) - 1;
    const beYear = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy')) + 543;
    const hm = Utilities.formatDate(d, 'Asia/Bangkok', 'HH.mm');
    return day + ' ' + (THAI_MONTHS_SHORT_GS[monthIdx] || '') + ' ' + beYear + ' เวลา ' + hm + ' น.';
  } catch (e) {
    return String(val);
  }
}

function sendRequesterStatusEmailGs(booking, eventType, extra) {
  const settings = getSettingsMap();
  const enabled = String(settings.enableRequesterEmail !== undefined ? settings.enableRequesterEmail : 'true').toLowerCase() !== 'false';
  if (!enabled) {
    return { sent: false, skipped: true, reason: 'disabled' };
  }

  const toEmail = sanitizeEmailInputGs(booking && booking.userEmail);
  if (!toEmail) {
    return { sent: false, skipped: true, reason: 'no_valid_email' };
  }

  const quota = MailApp.getRemainingDailyQuota();
  if (quota <= 0) {
    return { sent: false, error: 'โควตาการส่งอีเมลของ Google Apps Script วันนี้เต็มแล้ว' };
  }

  const opts = extra || {};
  const bookingId = String((booking && booking.id) || '').trim();
  const appBaseUrl = sanitizeHttpUrlGs(getClientAppBaseUrlGs());
  const statusUrl = appBaseUrl && bookingId
    ? appBaseUrl + '?bookingId=' + encodeURIComponent(bookingId)
    : appBaseUrl;
  const pdfUrl = sanitizeHttpUrlGs(opts.type3PdfUrl || (booking && booking.type3PdfUrl) || '');
  const driverName = String((booking && booking.driverName) || '').trim();
  const driverPhone = String(opts.driverPhone || '').trim();

  let badgeText = 'รอตรวจสอบ';
  let badgeBg = '#fef3c7';
  let badgeColor = '#92400e';
  let headline = 'ยืนยันการรับคำขอใช้รถเรียบร้อยแล้ว';
  let intro = 'ระบบได้รับคำขอใช้รถของท่านแล้ว และกำลังส่งต่อให้ผู้ดูแลระบบพิจารณาอนุมัติ';
  let subjectPrefix = '[รับคำขอใช้รถ]';

  if (eventType === 'approved') {
    badgeText = 'อนุมัติแล้ว';
    badgeBg = '#d1fae5';
    badgeColor = '#065f46';
    headline = 'คำขอใช้รถของท่านได้รับการอนุมัติแล้ว';
    intro = 'คำขอใช้รถของท่านผ่านการอนุมัติเรียบร้อยแล้ว ท่านสามารถตรวจสอบรายละเอียดได้จากด้านล่าง';
    subjectPrefix = '[อนุมัติแล้ว]';
  } else if (eventType === 'assigned') {
    badgeText = 'อนุมัติและมอบหมาย พขร. แล้ว';
    badgeBg = '#d1fae5';
    badgeColor = '#065f46';
    headline = 'อนุมัติและมอบหมายพนักงานขับรถเรียบร้อยแล้ว';
    intro = 'คำขอใช้รถของท่านได้รับการอนุมัติพร้อมมอบหมายพนักงานขับรถเรียบร้อยแล้ว สามารถติดต่อประสานงานก่อนเดินทางได้ทันที';
    subjectPrefix = '[อนุมัติ & มอบหมาย พขร.]';
  } else if (eventType === 'rejected') {
    badgeText = 'ไม่อนุมัติ';
    badgeBg = '#fee2e2';
    badgeColor = '#991b1b';
    headline = 'แจ้งผลการพิจารณาคำขอใช้รถ';
    intro = 'ขออภัย คำขอใช้รถของท่านไม่ได้รับการอนุมัติในช่วงเวลาดังกล่าว กรุณาตรวจสอบหรือยื่นคำขอใหม่';
    subjectPrefix = '[ไม่อนุมัติ]';
  }

  const rawSubject = subjectPrefix + (bookingId ? ' เลขที่ ' + bookingId : '') + ' - ' + String((booking && booking.destination) || 'ระบบขอใช้รถ รร.สว.ยล.');
  const subject = rawSubject.replace(/[\r\n]+/g, ' ').trim();

  const startStr = formatThaiDateTimeForEmailGs(booking && booking.start);
  const endStr = formatThaiDateTimeForEmailGs(booking && booking.end);

  const plainBody =
    headline + '\n' +
    'สถานะ: ' + badgeText + '\n' +
    (bookingId ? 'เลขที่คำขอ: ' + bookingId + '\n' : '') +
    'ผู้ขอใช้รถ: ' + String((booking && booking.requester) || '-') + '\n' +
    'รถที่ขอใช้: ' + String((booking && booking.vehicles) || '-') + '\n' +
    'วัตถุประสงค์: ' + String((booking && booking.purpose) || '-') + '\n' +
    'เส้นทาง: ' + String((booking && booking.origin) || '-') + ' -> ' + String((booking && booking.destination) || '-') + '\n' +
    'ออกเดินทาง: ' + startStr + '\n' +
    'กลับถึงโรงเรียน: ' + endStr + '\n' +
    (driverName ? 'พนักงานขับรถ: ' + driverName + (driverPhone ? ' (' + driverPhone + ')' : '') + '\n' : '') +
    (statusUrl ? 'ตรวจสอบสถานะล่าสุด: ' + statusUrl + '\n' : '') +
    (pdfUrl ? 'ดูเอกสารแบบที่ ๓ (PDF): ' + pdfUrl + '\n' : '');

  const htmlBody =
    '<div style="font-family:Kanit,Sarabun,Arial,sans-serif;background:#f8fafc;padding:24px;color:#0f172a;">' +
      '<div style="max-width:600px;margin:0 auto;background:#ffffff;border-radius:20px;border:1px solid #e2e8f0;overflow:hidden;">' +
        '<div style="background:#0f172a;padding:22px 24px;color:#ffffff;">' +
          '<p style="margin:0;font-size:12px;color:#94a3b8;font-weight:700;">ระบบขอใช้รถส่วนกลาง • โรงเรียนเฉลิมพระเกียรติสมเด็จพระศรีนครินทร์ ยะลา</p>' +
          '<h2 style="margin:6px 0 0;font-size:20px;font-weight:800;color:#ffffff;">' + escapeHtml(headline) + '</h2>' +
        '</div>' +
        '<div style="padding:24px;">' +
          '<div style="display:inline-block;padding:6px 14px;border-radius:999px;background:' + badgeBg + ';color:' + badgeColor + ';font-size:13px;font-weight:800;margin-bottom:14px;">' +
            escapeHtml(badgeText) +
          '</div>' +
          '<p style="margin:0 0 18px;font-size:14px;line-height:1.6;color:#334155;">' + escapeHtml(intro) + '</p>' +
          '<table style="width:100%;border-collapse:collapse;background:#f8fafc;border-radius:12px;overflow:hidden;font-size:13px;">' +
            (bookingId ? '<tr><td style="padding:10px 14px;color:#64748b;font-weight:700;width:36%;border-bottom:1px solid #e2e8f0;">เลขที่คำขอ</td><td style="padding:10px 14px;font-weight:800;color:#0f172a;border-bottom:1px solid #e2e8f0;">' + escapeHtml(bookingId) + '</td></tr>' : '') +
            '<tr><td style="padding:10px 14px;color:#64748b;font-weight:700;border-bottom:1px solid #e2e8f0;">ผู้ขอใช้รถ</td><td style="padding:10px 14px;font-weight:700;color:#0f172a;border-bottom:1px solid #e2e8f0;">' + escapeHtml((booking && booking.requester) || '-') + '</td></tr>' +
            '<tr><td style="padding:10px 14px;color:#64748b;font-weight:700;border-bottom:1px solid #e2e8f0;">ประเภทรถ</td><td style="padding:10px 14px;font-weight:700;color:#0f172a;border-bottom:1px solid #e2e8f0;">' + escapeHtml((booking && booking.vehicles) || '-') + '</td></tr>' +
            '<tr><td style="padding:10px 14px;color:#64748b;font-weight:700;border-bottom:1px solid #e2e8f0;">วัตถุประสงค์</td><td style="padding:10px 14px;color:#0f172a;border-bottom:1px solid #e2e8f0;">' + escapeHtml((booking && booking.purpose) || '-') + '</td></tr>' +
            '<tr><td style="padding:10px 14px;color:#64748b;font-weight:700;border-bottom:1px solid #e2e8f0;">เส้นทาง</td><td style="padding:10px 14px;color:#0f172a;border-bottom:1px solid #e2e8f0;">' + escapeHtml((booking && booking.origin) || '-') + ' → ' + escapeHtml((booking && booking.destination) || '-') + '</td></tr>' +
            '<tr><td style="padding:10px 14px;color:#64748b;font-weight:700;border-bottom:1px solid #e2e8f0;">วันเวลาออก</td><td style="padding:10px 14px;color:#0f172a;border-bottom:1px solid #e2e8f0;">' + escapeHtml(startStr) + '</td></tr>' +
            '<tr><td style="padding:10px 14px;color:#64748b;font-weight:700;">วันเวลากลับ</td><td style="padding:10px 14px;color:#0f172a;">' + escapeHtml(endStr) + '</td></tr>' +
          '</table>' +
          (driverName ?
            '<div style="margin-top:16px;padding:14px 16px;background:#ecfdf5;border:1px solid #a7f3d0;border-radius:12px;">' +
              '<p style="margin:0;font-size:12px;color:#047857;font-weight:800;">พนักงานขับรถที่ได้รับมอบหมาย</p>' +
              '<p style="margin:4px 0 0;font-size:15px;color:#064e3b;font-weight:800;">' + escapeHtml(driverName) + (driverPhone ? ' • โทร ' + escapeHtml(driverPhone) : '') + '</p>' +
            '</div>'
          : '') +
          '<div style="margin-top:20px;">' +
            (statusUrl ? '<a href="' + escapeHtml(statusUrl) + '" style="display:inline-block;background:#0f172a;color:#ffffff;text-decoration:none;padding:11px 18px;border-radius:12px;font-size:13px;font-weight:700;margin-right:8px;margin-bottom:8px;">ตรวจสอบสถานะคำขอ</a>' : '') +
            (pdfUrl ? '<a href="' + escapeHtml(pdfUrl) + '" style="display:inline-block;background:#059669;color:#ffffff;text-decoration:none;padding:11px 18px;border-radius:12px;font-size:13px;font-weight:700;margin-bottom:8px;">เปิดเอกสารแบบที่ ๓ (PDF)</a>' : '') +
          '</div>' +
        '</div>' +
      '</div>' +
    '</div>';

  MailApp.sendEmail({
    to: toEmail,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    name: 'ระบบขอใช้รถ รร.สว.ยล.'
  });

  return { sent: true, to: toEmail };
}

function sendTestRequesterEmail(toEmail, adminPin) {
  try {
    requireAdmin(adminPin);
    const cleanEmail = sanitizeEmailInputGs(toEmail);
    if (!cleanEmail) {
      return { success: false, message: 'กรุณาระบุอีเมลปลายทางให้ถูกต้อง' };
    }
    const quota = MailApp.getRemainingDailyQuota();
    if (quota <= 0) {
      return { success: false, message: 'โควตาการส่งอีเมลของ Google Apps Script วันนี้เต็มแล้ว' };
    }
    const sampleBooking = {
      id: 'TEST/2569',
      requester: 'ผู้ทดสอบระบบ',
      vehicles: 'รถตู้ (ใหม่)',
      purpose: 'ทดสอบระบบแจ้งเตือนอีเมลอัตโนมัติ',
      origin: 'รร.สว.ยล.',
      destination: 'สำนักงานเขตพื้นที่การศึกษา',
      start: new Date().toISOString(),
      end: new Date(Date.now() + 2 * 3600 * 1000).toISOString(),
      driverName: 'พนักงานขับรถตัวอย่าง',
      userEmail: cleanEmail
    };
    const res = sendRequesterStatusEmailGs(sampleBooking, 'assigned', { driverPhone: '081-234-5678' });
    if (res && res.sent) {
      return { success: true, message: 'ส่งอีเมลทดสอบไปยัง ' + cleanEmail + ' สำเร็จแล้ว (โควตาคงเหลือวันนี้: ' + MailApp.getRemainingDailyQuota() + ')' };
    }
    return { success: false, message: res && res.reason === 'disabled' ? 'กรุณาเปิดใช้งาน "ส่งอีเมลอัตโนมัติหาผู้ขอใช้รถ" และบันทึกการตั้งค่าก่อนทดสอบ' : (res && res.error ? res.error : 'ไม่สามารถส่งอีเมลทดสอบได้') };
  } catch (error) {
    const msg = error && error.message ? error.message : String(error);
    if (/permission|Authorization is required|MailApp/i.test(msg)) {
      return { success: false, message: 'ยังไม่ได้อนุญาตสิทธิ์ MailApp กรุณารันฟังก์ชัน authorizeGoogleServices ใน Apps Script Editor แล้ว Deploy ใหม่' };
    }
    return { success: false, message: msg };
  }
}

// ============================================================================
// GOOGLE SLIDES TEMPLATE (แบบที่ 3) -> PDF EXPORT
// ============================================================================

const THAI_MONTHS_SLIDE = [
  'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
  'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
];

const VEHICLE_PLATES_GS = {
  'รถตู้ (เก่า)': 'นข 1020 ยะลา',
  'รถตู้ (ใหม่)': 'นข 1812 ยะลา',
  'รถกระบะ': 'กฉ 2496 ยะลา',
  'รถบัส': '40-0209 ยะลา',
  'รถ 6 ล้อ': '40-0208 ยะลา'
};

function extractSlideIdGs(input) {
  const str = String(input || '').trim();
  if (!str) return '';
  const match = str.match(/\/presentation\/d\/([a-zA-Z0-9_-]+)/);
  if (match && match[1]) return match[1];
  const idOnly = str.match(/^[a-zA-Z0-9_-]{15,}$/);
  return idOnly ? str : '';
}

function extractDriveFolderIdGs(input) {
  const str = String(input || '').trim();
  if (!str) return '';
  const match = str.match(/\/folders\/([a-zA-Z0-9_-]+)/);
  if (match && match[1]) return match[1];
  const idOnly = str.match(/^[a-zA-Z0-9_-]{15,}$/);
  return idOnly ? str : '';
}

function saveSlideTemplateId(templateInput, adminPin, folderInput, autoGenerate) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireAdmin(adminPin);
    const cleanId = templateInput ? extractSlideIdGs(templateInput) : '';
    if (templateInput && !cleanId) {
      return { success: false, message: 'รูปแบบลิงก์หรือรหัส Google Slides ไม่ถูกต้อง' };
    }
    const cleanFolderId = folderInput ? extractDriveFolderIdGs(folderInput) : '';
    if (folderInput && !cleanFolderId) {
      return { success: false, message: 'รูปแบบลิงก์หรือรหัสโฟลเดอร์ Google Drive ไม่ถูกต้อง' };
    }
    const sheet = getOrCreateSheet(SHEET_NAMES.SETTINGS);
    const existing = getSettingsMap();
    existing.type3SlideTemplateId = cleanId;
    if (folderInput !== undefined) {
      existing.type3PdfFolderId = cleanFolderId || DEFAULT_TYPE3_PDF_FOLDER_ID;
    } else if (!existing.type3PdfFolderId) {
      existing.type3PdfFolderId = DEFAULT_TYPE3_PDF_FOLDER_ID;
    }
    if (autoGenerate !== undefined) {
      existing.autoGenerateType3Pdf = autoGenerate ? 'true' : 'false';
    } else if (existing.autoGenerateType3Pdf === undefined) {
      existing.autoGenerateType3Pdf = 'true';
    }
    writeSettingsMapRowsGs(sheet, existing);
    bumpDataRevisionGs();
    return {
      success: true,
      templateId: cleanId,
      folderId: existing.type3PdfFolderId,
      autoGenerate: String(existing.autoGenerateType3Pdf).toLowerCase() !== 'false',
      message: 'บันทึกการตั้งค่าแม่แบบและโฟลเดอร์ Google Drive สำเร็จ'
    };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function formatThaiFullDateBEGs(dateVal) {
  const d = parseDateGs(dateVal);
  if (!d) return '-';
  const day = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'd'));
  const monthIdx = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'M')) - 1;
  const beYear = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy')) + 543;
  return day + ' ' + (THAI_MONTHS_SLIDE[monthIdx] || '') + ' ' + beYear;
}

function buildType3PlaceholderMapGs(b) {
  const now = new Date();
  const docDay = String(Number(Utilities.formatDate(now, 'Asia/Bangkok', 'd')));
  const docMonth = THAI_MONTHS_SLIDE[Number(Utilities.formatDate(now, 'Asia/Bangkok', 'M')) - 1] || '';
  const docYear = String(Number(Utilities.formatDate(now, 'Asia/Bangkok', 'yyyy')) + 543);

  const start = parseDateGs(b.start);
  const end = parseDateGs(b.end);
  const startDate = formatThaiFullDateBEGs(start);
  const startTime = !start ? '-' : Utilities.formatDate(start, 'Asia/Bangkok', 'HH.mm') + ' น.';
  const endDate = formatThaiFullDateBEGs(end);
  const endTime = !end ? '-' : Utilities.formatDate(end, 'Asia/Bangkok', 'HH.mm') + ' น.';

  let plate = String(b.licensePlate || '').trim();
  if (!plate && b.vehicles) {
    const matched = String(b.vehicles).split(',').map(function(v) {
      const name = v.trim();
      return VEHICLE_PLATES_GS[name] ? name + ' (' + VEHICLE_PLATES_GS[name] + ')' : name;
    }).filter(Boolean);
    plate = matched.join(', ');
  }

  const statusLabel = b.status === 'approved'
    ? 'อนุมัติแล้ว'
    : (b.status === 'pending' ? 'รออนุมัติ' : (b.status === 'rejected' ? 'ไม่อนุมัติ' : 'ยกเลิก'));

  return {
    '{{id}}': String(b.id || '-'),
    '{{docDay}}': docDay,
    '{{docMonth}}': docMonth,
    '{{docYear}}': docYear,
    '{{docDate}}': docDay + ' ' + docMonth + ' ' + docYear,
    '{{requester}}': String(b.requester || '-'),
    '{{requesterName}}': String(b.requester || '-'),
    '{{requesterPos}}': String(b.requesterPos || '-'),
    '{{contact}}': String(b.contact || '-'),
    '{{requesterPhone}}': String(b.contact || '-'),
    '{{origin}}': String(b.origin || 'โรงเรียนเฉลิมพระเกียรติสมเด็จพระศรีนครินทร์ ยะลา'),
    '{{destination}}': String(b.destination || '-'),
    '{{purpose}}': String(b.purpose || '-'),
    '{{objective}}': String(b.purpose || '-'),
    '{{passengers}}': b.passengers !== undefined && b.passengers !== '' ? String(b.passengers) : '-',
    '{{startDate}}': startDate,
    '{{startTime}}': startTime,
    '{{startDateTime}}': startDate + ' เวลา ' + startTime,
    '{{endDate}}': endDate,
    '{{endTime}}': endTime,
    '{{endDateTime}}': endDate + ' เวลา ' + endTime,
    '{{vehicleName}}': String(b.vehicles || '-'),
    '{{vehicles}}': String(b.vehicles || '-'),
    '{{licensePlate}}': plate || String(b.vehicles || '-'),
    '{{driverName}}': String(b.driverName || '-'),
    '{{startMile}}': String(b.startMile || '-'),
    '{{endMile}}': String(b.endMile || '-'),
    '{{distance}}': String(b.distance || '-'),
    '{{statusLabel}}': statusLabel,
    '{{approveMark}}': b.status === 'approved' ? '☑' : '☐',
    '{{rejectMark}}': b.status === 'rejected' ? '☑' : '☐'
  };
}


function createType3SlideTemplate(adminPin) {
  try {
    requireAdmin(adminPin);
    const title = 'แม่แบบเอกสารแบบที่ 3 - ใบขออนุญาตใช้รถส่วนกลาง (SWYL)';
    let presId = '';

    // พยายามสร้างขนาด A4 แนวตั้งผ่าน Slides REST API ก่อน
    try {
      const token = ScriptApp.getOAuthToken();
      const res = UrlFetchApp.fetch('https://slides.googleapis.com/v1/presentations', {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + token },
        payload: JSON.stringify({
          title: title,
          pageSize: {
            width: { magnitude: 595.28, unit: 'PT' },
            height: { magnitude: 841.89, unit: 'PT' }
          }
        }),
        muteHttpExceptions: true
      });
      if (res.getResponseCode() === 200) {
        presId = JSON.parse(res.getContentText()).presentationId || '';
      }
    } catch (restErr) {
      Logger.log('REST createType3SlideTemplate fallback: ' + restErr);
    }

    const pres = presId ? SlidesApp.openById(presId) : SlidesApp.create(title);
    presId = pres.getId();
    const slide = pres.getSlides()[0];

    // ลบกล่องข้อความเริ่มต้น
    slide.getPageElements().forEach(function(el) { el.remove(); });

    const pageW = pres.getPageWidth();
    const margin = 45;
    const contentW = pageW - margin * 2;

    function addTextBox(left, top, width, height, text, fontSize, bold, align, hasBorder) {
      const box = slide.insertTextBox(text, left, top, width, height);
      const tr = box.getText();
      tr.getTextStyle()
        .setFontFamily('Sarabun')
        .setFontSize(fontSize)
        .setBold(Boolean(bold))
        .setForegroundColor('#0f172a');
      if (align) {
        tr.getParagraphStyle().setParagraphAlignment(align);
      }
      if (hasBorder) {
        box.getBorder().setWeight(0.75);
        box.getBorder().getLineFill().setSolidFill('#334155');
      }
      return box;
    }

    addTextBox(margin, 28, contentW, 24, 'แบบ ๓', 12, true, SlidesApp.ParagraphAlignment.END, false);
    addTextBox(margin, 52, contentW, 34, 'ใบขออนุญาตใช้รถส่วนกลาง', 18, true, SlidesApp.ParagraphAlignment.CENTER, false);
    addTextBox(margin, 90, contentW, 24, 'วันที่ {{docDay}} เดือน {{docMonth}} พ.ศ. {{docYear}}', 13, false, SlidesApp.ParagraphAlignment.END, false);

    const bodyText =
      'เรียน  ผู้อำนวยการโรงเรียนเฉลิมพระเกียรติสมเด็จพระศรีนครินทร์ ยะลา\n\n' +
      '        ข้าพเจ้า  {{requester}}    ตำแหน่ง  {{requesterPos}}\n' +
      'หมายเลขโทรศัพท์  {{contact}}    เลขที่คำขอ  {{id}}\n' +
      'ขออนุญาตใช้รถส่วนกลางไปที่  {{destination}}\n' +
      'เพื่อ  {{purpose}}    จำนวนผู้ร่วมเดินทาง  {{passengers}}  คน\n' +
      'ตั้งแต่วันที่  {{startDate}}    เวลา  {{startTime}}\n' +
      'ถึงวันที่  {{endDate}}    เวลา  {{endTime}}';
    addTextBox(margin, 122, contentW, 185, bodyText, 13, false, SlidesApp.ParagraphAlignment.START, false);

    const signReqText =
      'ลงชื่อ ........................................................ ผู้ขออนุญาต\n' +
      '( {{requester}} )\n' +
      'ตำแหน่ง {{requesterPos}}';
    addTextBox(pageW - 310, 315, 265, 75, signReqText, 13, false, SlidesApp.ParagraphAlignment.CENTER, false);

    const headText =
      'ความเห็นหัวหน้างานยานพาหนะ\n' +
      'ได้ตรวจสอบแล้ว เห็นควรอนุญาตให้ใช้รถ: {{vehicleName}}   ทะเบียน: {{licensePlate}}\n' +
      'มอบหมายให้: {{driverName}}   เป็นพนักงานขับรถ\n' +
      'เลขไมล์ก่อนเดินทาง: {{startMile}}     เมื่อกลับ: {{endMile}}     ระยะทาง: {{distance}} กม.\n\n' +
      'ลงชื่อ ........................................................ หัวหน้างานยานพาหนะ\n' +
      '(นายนพนรินทร์ แก้วทา)';
    addTextBox(margin, 405, contentW, 180, headText, 12.5, false, SlidesApp.ParagraphAlignment.START, true);

    const orderText =
      'คำสั่งผู้อำนวยการ\n' +
      '{{approveMark}} อนุญาต      {{rejectMark}} ไม่อนุญาต เนื่องจาก ..................................................\n\n' +
      'ลงชื่อ ........................................................ ผู้อนุมัติ\n' +
      '(นายพนา อรัญภาค)\n' +
      'ผู้อำนวยการโรงเรียนเฉลิมพระเกียรติสมเด็จพระศรีนครินทร์ ยะลา';
    addTextBox(margin, 600, contentW, 165, orderText, 12.5, false, SlidesApp.ParagraphAlignment.START, true);

    pres.saveAndClose();

    saveSlideTemplateId(presId, adminPin);

    return {
      success: true,
      presentationId: presId,
      presentationUrl: 'https://docs.google.com/presentation/d/' + presId + '/edit'
    };
  } catch (error) {
    const msg = String(error && error.message ? error.message : error);
    const isScriptAuthErr =
      msg.indexOf('คุณไม่ได้รับอนุญาตให้เรียกใช้') !== -1 ||
      msg.indexOf('You do not have permission to call') !== -1 ||
      msg.indexOf('Specified permissions are not sufficient') !== -1 ||
      msg.indexOf('Authorization is required') !== -1;

    if (isScriptAuthErr) {
      return {
        success: false,
        message: 'Apps Script ยังไม่ได้รับอนุญาตสิทธิ์ Google Drive / Slides\nวิธีแก้ไข:\n1. เปิดหน้าตัวแก้ไขโค้ด Apps Script\n2. ด้านบนเลือกฟังก์ชัน "authorizeGoogleServices" แล้วกดปุ่ม "เรียกใช้ (Run)" และกดยอมรับสิทธิ์\n3. กด "ทำให้ใช้งานได้ (Deploy) > จัดการการทำให้ใช้งานได้ > แก้ไข (ไอคอนดินสอ) > เลือก เวอร์ชันใหม่ > ทำให้ใช้งานได้"\n(รายละเอียด: ' + msg + ')'
      };
    }
    return { success: false, message: 'สร้างแม่แบบ Google Slide ไม่สำเร็จ: ' + msg };
  }
}

function sanitizePdfFileNamePartGs(str) {
  return String(str || '')
    .replace(/[\\/:*?"<>|]+/g, '_')
    .replace(/\s+/g, '_')
    .slice(0, 60);
}

function getBookingThaiYearGs(booking) {
  if (booking && booking.id) {
    const idMatch = String(booking.id).trim().match(/^\d+\/(\d{4})$/);
    if (idMatch && idMatch[1]) {
      return idMatch[1];
    }
  }
  if (booking && booking.start) {
    const d = parseDateGs(booking.start);
    if (d) {
      return String(Number(Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy')) + 543);
    }
  }
  return String(Number(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy')) + 543);
}

function findYearlySubfolderInParentRestGs(parentId, yearStr, token) {
  const safeParent = String(parentId || '').replace(/'/g, "\\'");
  const safeYear = String(yearStr || '').replace(/'/g, "\\'");
  const exactName = 'ปี ' + safeYear;
  const q =
    "'" + safeParent + "' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false and (name = '" +
    exactName + "' or name = '" + safeYear + "')";
  const url =
    'https://www.googleapis.com/drive/v3/files?q=' + encodeURIComponent(q) +
    '&fields=files(id,name)&pageSize=10&supportsAllDrives=true&includeItemsFromAllDrives=true';
  const res = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() === 200) {
    const files = (JSON.parse(res.getContentText() || '{}').files) || [];
    for (let i = 0; i < files.length; i++) {
      if (files[i].name === 'ปี ' + yearStr) return files[i].id;
    }
    if (files.length > 0 && files[0].id) return files[0].id;
  }
  return '';
}

function getOrCreateYearlyPdfFolderGs(parentFolderIdInput, thaiYear) {
  const rootFolderId = extractDriveFolderIdGs(parentFolderIdInput) || DEFAULT_TYPE3_PDF_FOLDER_ID;
  const yearStr = String(thaiYear || (Number(Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy')) + 543)).replace(/[^0-9]/g, '');
  if (!rootFolderId || !yearStr) return rootFolderId;

  const targetFolderName = 'ปี ' + yearStr;
  let lock = null;
  let lockHeld = false;

  try {
    const token = ScriptApp.getOAuthToken();

    // หากผู้ดูแลนำ ID ของโฟลเดอร์ปี (เช่น ปี 2569) มาตั้งค่าโดยตรง ไม่ต้องสร้างโฟลเดอร์ซ้อน
    try {
      const parentMetaRes = UrlFetchApp.fetch(
        'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(rootFolderId) + '?fields=id,name&supportsAllDrives=true',
        { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
      );
      if (parentMetaRes.getResponseCode() === 200) {
        const parentName = String(JSON.parse(parentMetaRes.getContentText() || '{}').name || '').trim();
        if (parentName === targetFolderName || parentName === yearStr) {
          return rootFolderId;
        }
      }
    } catch (metaErr) {
      Logger.log('Parent folder name check ignored: ' + metaErr);
    }

    const existingId = findYearlySubfolderInParentRestGs(rootFolderId, yearStr, token);
    if (existingId) return existingId;

    try {
      lock = LockService.getScriptLock();
      lockHeld = lock.tryLock(5000);
    } catch (lockErr) {
      lockHeld = false;
    }

    if (lockHeld) {
      const recheckId = findYearlySubfolderInParentRestGs(rootFolderId, yearStr, token);
      if (recheckId) return recheckId;
    }

    const createRes = UrlFetchApp.fetch(
      'https://www.googleapis.com/drive/v3/files?fields=id&supportsAllDrives=true',
      {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + token },
        payload: JSON.stringify({
          name: targetFolderName,
          mimeType: 'application/vnd.google-apps.folder',
          parents: [rootFolderId]
        }),
        muteHttpExceptions: true
      }
    );
    if (createRes.getResponseCode() >= 200 && createRes.getResponseCode() < 300) {
      const created = JSON.parse(createRes.getContentText() || '{}');
      if (created && created.id) return created.id;
    }

    // Fallback ด้วย DriveApp
    const parentFolder = DriveApp.getFolderById(rootFolderId);
    const iter = parentFolder.getFoldersByName(targetFolderName);
    if (iter.hasNext()) return iter.next().getId();
    const createdFolder = parentFolder.createFolder(targetFolderName);
    return createdFolder.getId();
  } catch (err) {
    Logger.log('getOrCreateYearlyPdfFolderGs fallback to root folder: ' + err);
    return rootFolderId;
  } finally {
    if (lockHeld && lock) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function overwriteDriveFileViaRestGs(fileId, pdfBlob, fileName, addParents, removeParents) {
  const token = ScriptApp.getOAuthToken();
  const boundary = 'swyl_pdf_boundary_' + Utilities.getUuid().replace(/-/g, '');
  const metadataPart =
    '--' + boundary + '\r\n' +
    'Content-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify({ name: fileName }) + '\r\n' +
    '--' + boundary + '\r\n' +
    'Content-Type: application/pdf\r\n\r\n';
  const closingPart = '\r\n--' + boundary + '--';

  const bodyBytes = Utilities.newBlob(metadataPart).getBytes()
    .concat(pdfBlob.getBytes())
    .concat(Utilities.newBlob(closingPart).getBytes());

  let patchUrl =
    'https://www.googleapis.com/upload/drive/v3/files/' + encodeURIComponent(fileId) +
    '?uploadType=multipart&fields=id,webViewLink&supportsAllDrives=true';
  if (addParents) {
    patchUrl += '&addParents=' + encodeURIComponent(addParents);
    if (removeParents) {
      patchUrl += '&removeParents=' + encodeURIComponent(removeParents);
    }
  }

  const res = UrlFetchApp.fetch(
    patchUrl,
    {
      method: 'patch',
      contentType: 'multipart/related; boundary=' + boundary,
      headers: { Authorization: 'Bearer ' + token },
      payload: bodyBytes,
      muteHttpExceptions: true
    }
  );
  if (res.getResponseCode() >= 200 && res.getResponseCode() < 300) {
    const json = JSON.parse(res.getContentText() || '{}');
    if (json && json.id) {
      return {
        fileId: json.id,
        pdfUrl: json.webViewLink || ('https://drive.google.com/file/d/' + json.id + '/view')
      };
    }
  }
  Logger.log('overwriteDriveFileViaRestGs status=' + res.getResponseCode() + ' body=' + res.getContentText());
  return null;
}

function createDriveFileViaRestGs(pdfBlob, folderId, fileName) {
  const token = ScriptApp.getOAuthToken();
  const boundary = 'swyl_pdf_create_' + Utilities.getUuid().replace(/-/g, '');
  const metadata = { name: fileName || pdfBlob.getName() };
  if (folderId) {
    metadata.parents = [folderId];
  }
  const metadataPart =
    '--' + boundary + '\r\n' +
    'Content-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify(metadata) + '\r\n' +
    '--' + boundary + '\r\n' +
    'Content-Type: application/pdf\r\n\r\n';
  const closingPart = '\r\n--' + boundary + '--';

  const bodyBytes = Utilities.newBlob(metadataPart).getBytes()
    .concat(pdfBlob.getBytes())
    .concat(Utilities.newBlob(closingPart).getBytes());

  const res = UrlFetchApp.fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,webViewLink&supportsAllDrives=true',
    {
      method: 'post',
      contentType: 'multipart/related; boundary=' + boundary,
      headers: { Authorization: 'Bearer ' + token },
      payload: bodyBytes,
      muteHttpExceptions: true
    }
  );
  if (res.getResponseCode() >= 200 && res.getResponseCode() < 300) {
    const json = JSON.parse(res.getContentText() || '{}');
    if (json && json.id) {
      return {
        fileId: json.id,
        pdfUrl: json.webViewLink || ('https://drive.google.com/file/d/' + json.id + '/view')
      };
    }
  }
  Logger.log('createDriveFileViaRestGs status=' + res.getResponseCode() + ' body=' + res.getContentText());
  return null;
}

function cleanupTempDriveFileGs(fileId, fileObj) {
  if (fileId) {
    try {
      const token = ScriptApp.getOAuthToken();
      const delRes = UrlFetchApp.fetch(
        'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(fileId) + '?supportsAllDrives=true',
        {
          method: 'delete',
          headers: { Authorization: 'Bearer ' + token },
          muteHttpExceptions: true
        }
      );
      if (delRes.getResponseCode() >= 200 && delRes.getResponseCode() < 300) {
        return;
      }
    } catch (e) {}
  }
  if (fileObj) {
    try { fileObj.setTrashed(true); } catch (e2) {}
  } else if (fileId) {
    try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e3) {}
  }
}

function savePdfBlobToTargetFolderGs(pdfBlob, folderIdInput, previousFileId) {
  const folderId = extractDriveFolderIdGs(folderIdInput) || DEFAULT_TYPE3_PDF_FOLDER_ID;
  const token = ScriptApp.getOAuthToken();

  // หากมีไฟล์ PDF เดิมของคำขอนี้อยู่แล้ว ให้อัปเดตทับไฟล์เดิม (คงลิงก์เดิมและย้ายเข้าโฟลเดอร์ปีอัตโนมัติถ้ายังไม่อยู่ในโฟลเดอร์ปี)
  if (previousFileId) {
    try {
      const checkRes = UrlFetchApp.fetch(
        'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(previousFileId) + '?fields=id,trashed,parents&supportsAllDrives=true',
        { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
      );
      let notTrashed = false;
      let existingParents = [];
      if (checkRes.getResponseCode() === 200) {
        const info = JSON.parse(checkRes.getContentText() || '{}');
        notTrashed = Boolean(info && info.id && !info.trashed);
        existingParents = Array.isArray(info.parents) ? info.parents : [];
      } else if (checkRes.getResponseCode() >= 500) {
        const existingFile = DriveApp.getFileById(previousFileId);
        notTrashed = !existingFile.isTrashed();
      }
      if (notTrashed) {
        const needsMove = folderId && existingParents.indexOf(folderId) === -1;
        const overwritten = overwriteDriveFileViaRestGs(
          previousFileId,
          pdfBlob,
          pdfBlob.getName(),
          needsMove ? folderId : '',
          needsMove ? existingParents.join(',') : ''
        );
        if (overwritten) {
          return overwritten;
        }
      }
    } catch (overwriteErr) {
      Logger.log('Overwrite previous PDF fallback to create: ' + overwriteErr);
    }
  }

  // สร้างไฟล์ใหม่ผ่าน Drive REST API (เร็วกว่า DriveApp และไม่ค่อยติด DEADLINE_EXCEEDED)
  try {
    const createdViaRest = createDriveFileViaRestGs(pdfBlob, folderId, pdfBlob.getName());
    if (createdViaRest) {
      if (previousFileId && String(previousFileId) !== String(createdViaRest.fileId)) {
        cleanupTempDriveFileGs(previousFileId, null);
      }
      return createdViaRest;
    }
  } catch (restCreateErr) {
    Logger.log('REST create PDF fallback to DriveApp: ' + restCreateErr);
  }

  let savedFile = null;
  if (folderId) {
    try {
      const folder = DriveApp.getFolderById(folderId);
      savedFile = folder.createFile(pdfBlob);
    } catch (folderErr) {
      Logger.log('Cannot access target folder ' + folderId + ', saving to root: ' + folderErr);
      savedFile = DriveApp.createFile(pdfBlob);
    }
  } else {
    savedFile = DriveApp.createFile(pdfBlob);
  }

  if (previousFileId && savedFile && String(previousFileId) !== String(savedFile.getId())) {
    try {
      DriveApp.getFileById(previousFileId).setTrashed(true);
    } catch (trashErr) {
      Logger.log('Trash previous PDF ignored: ' + trashErr);
    }
  }

  return {
    fileId: savedFile.getId(),
    pdfUrl: savedFile.getUrl()
  };
}

function updateBookingPdfColumnsGs(bookingId, fileId, pdfUrl) {
  try {
    const sheet = getOrCreateSheet(SHEET_NAMES.BOOKINGS);
    const rowIndex = findRowIndexById(sheet, bookingId);
    if (rowIndex === -1) return;

    const fileIdCol = HEADERS.Bookings.indexOf('type3PdfFileId') + 1;
    const urlCol = HEADERS.Bookings.indexOf('type3PdfUrl') + 1;
    const updatedCol = HEADERS.Bookings.indexOf('type3PdfUpdatedAt') + 1;
    const nowThai = formatThaiSheetDateTimeGs(new Date());

    if (fileIdCol > 0) sheet.getRange(rowIndex, fileIdCol).setValue(fileId || '');
    if (urlCol > 0) sheet.getRange(rowIndex, urlCol).setValue(pdfUrl || '');
    if (updatedCol > 0) sheet.getRange(rowIndex, updatedCol).setNumberFormat('@').setValue(nowThai);
    bumpDataRevisionGs();
  } catch (err) {
    Logger.log('updateBookingPdfColumnsGs error: ' + err);
  }
}

function renderAndSaveType3PdfInternal(templateId, targetBookings, options) {
  const opts = options || {};
  let tempFileToTrash = null;
  let workPresId = '';
  let currentStep = 'init';

  try {
    const token = ScriptApp.getOAuthToken();
    currentStep = 'check_template';
    let mimeType = '';
    try {
      const metaRes = UrlFetchApp.fetch(
        'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(templateId) + '?fields=id,mimeType&supportsAllDrives=true',
        { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
      );
      if (metaRes.getResponseCode() === 200) {
        mimeType = JSON.parse(metaRes.getContentText() || '{}').mimeType || '';
      } else if (metaRes.getResponseCode() === 404) {
        throw new Error('No item with the given ID: ' + templateId);
      }
    } catch (metaErr) {
      if (String(metaErr).indexOf('No item with the given ID') !== -1) throw metaErr;
      Logger.log('Drive REST meta fallback: ' + metaErr);
    }

    if (!mimeType) {
      const templateFile = DriveApp.getFileById(templateId);
      mimeType = templateFile.getMimeType();
    }

    if (mimeType !== MimeType.GOOGLE_SLIDES && mimeType !== 'application/vnd.google-apps.presentation') {
      return {
        success: false,
        message: 'ไฟล์แม่แบบที่ระบุไม่ใช่ Google Slides (พบชนิดไฟล์: ' + mimeType + ') กรุณาเปิดไฟล์ใน Google Slides แล้วเลือก "ไฟล์ > บันทึกเป็น Google สไลด์" ก่อนนำรหัสมาใช้งาน'
      };
    }

    const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmm');
    const single = targetBookings.length === 1 ? targetBookings[0] : null;
    const baseName = single
      ? 'แบบ3_' + sanitizePdfFileNamePartGs(single.id) + '_' + sanitizePdfFileNamePartGs(single.requester) + '_' + stamp
      : 'แบบ3_รวม_' + targetBookings.length + 'รายการ_' + stamp;

    currentStep = 'copy_template';
    try {
      const copyRes = UrlFetchApp.fetch(
        'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(templateId) + '/copy?fields=id&supportsAllDrives=true',
        {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + token },
          payload: JSON.stringify({ name: baseName }),
          muteHttpExceptions: true
        }
      );
      if (copyRes.getResponseCode() === 200) {
        workPresId = JSON.parse(copyRes.getContentText() || '{}').id || '';
      }
    } catch (copyErr) {
      Logger.log('Drive REST copy fallback: ' + copyErr);
    }

    if (!workPresId) {
      const copyFile = DriveApp.getFileById(templateId).makeCopy(baseName);
      tempFileToTrash = copyFile;
      workPresId = copyFile.getId();
    }

    let processedViaRest = false;

    // วิธีหลัก: ใช้ Slides REST API (batchUpdate)
    try {
      currentStep = 'rest_get_presentation';
      const presRes = UrlFetchApp.fetch('https://slides.googleapis.com/v1/presentations/' + workPresId, {
        headers: { Authorization: 'Bearer ' + token },
        muteHttpExceptions: true
      });

      if (presRes.getResponseCode() === 200) {
        const presJson = JSON.parse(presRes.getContentText() || '{}');
        const baseSlideIds = (presJson.slides || []).map(function(s) { return s.objectId; }).filter(Boolean);
        if (baseSlideIds.length === 0) {
          cleanupTempDriveFileGs(workPresId, tempFileToTrash);
          return { success: false, message: 'ไม่พบหน้าสไลด์ในไฟล์แม่แบบ' };
        }

        const slideIdGroups = [baseSlideIds.slice()];

        if (targetBookings.length > 1) {
          currentStep = 'rest_duplicate_slides';
          const dupRequests = [];
          for (let i = 1; i < targetBookings.length; i++) {
            baseSlideIds.forEach(function(sId) {
              dupRequests.push({ duplicateObject: { objectId: sId } });
            });
          }

          const dupRes = UrlFetchApp.fetch('https://slides.googleapis.com/v1/presentations/' + workPresId + ':batchUpdate', {
            method: 'post',
            contentType: 'application/json',
            headers: { Authorization: 'Bearer ' + token },
            payload: JSON.stringify({ requests: dupRequests }),
            muteHttpExceptions: true
          });

          if (dupRes.getResponseCode() !== 200) {
            throw new Error('REST duplicate failed: ' + dupRes.getContentText());
          }
          const dupJson = JSON.parse(dupRes.getContentText() || '{}');
          const replies = dupJson.replies || [];
          let rIdx = 0;
          for (let i = 1; i < targetBookings.length; i++) {
            const grp = [];
            for (let k = 0; k < baseSlideIds.length; k++) {
              const newId = replies[rIdx] && replies[rIdx].duplicateObject && replies[rIdx].duplicateObject.objectId;
              if (newId) grp.push(newId);
              rIdx++;
            }
            slideIdGroups.push(grp);
          }
        }

        currentStep = 'rest_replace_text';
        const replaceRequests = [];
        for (let i = 0; i < targetBookings.length; i++) {
          const map = buildType3PlaceholderMapGs(targetBookings[i]);
          const targetPageIds = slideIdGroups[i] || [];
          if (targetPageIds.length === 0) continue;

          Object.keys(map).forEach(function(tag) {
            replaceRequests.push({
              replaceAllText: {
                containsText: { text: tag, matchCase: true },
                replaceText: String(map[tag] !== undefined ? map[tag] : ''),
                pageObjectIds: targetPageIds
              }
            });
          });
        }

        if (replaceRequests.length > 0) {
          for (let start = 0; start < replaceRequests.length; start += 250) {
            const chunk = replaceRequests.slice(start, start + 250);
            const repRes = UrlFetchApp.fetch('https://slides.googleapis.com/v1/presentations/' + workPresId + ':batchUpdate', {
              method: 'post',
              contentType: 'application/json',
              headers: { Authorization: 'Bearer ' + token },
              payload: JSON.stringify({ requests: chunk }),
              muteHttpExceptions: true
            });
            if (repRes.getResponseCode() !== 200) {
              throw new Error('REST replace failed: ' + repRes.getContentText());
            }
          }
        }

        processedViaRest = true;
      }
    } catch (restErr) {
      Logger.log('Slides REST fallback to SlidesApp: ' + restErr);
    }

    // วิธีสำรอง: SlidesApp แบบแยกบันทึก 2 รอบ
    if (!processedViaRest) {
      currentStep = 'slidesapp_duplicate';
      let pres = SlidesApp.openById(workPresId);
      const initialSlides = pres.getSlides();
      if (!initialSlides || initialSlides.length === 0) {
        pres.saveAndClose();
        cleanupTempDriveFileGs(workPresId, tempFileToTrash);
        return { success: false, message: 'ไม่พบหน้าสไลด์ในไฟล์แม่แบบ' };
      }
      const perBookingCount = initialSlides.length;

      if (targetBookings.length > 1) {
        for (let i = 1; i < targetBookings.length; i++) {
          for (let k = 0; k < perBookingCount; k++) {
            pres.appendSlide(initialSlides[k]);
          }
        }
        pres.saveAndClose();
        pres = SlidesApp.openById(workPresId);
      }

      currentStep = 'slidesapp_replace';
      const allSlides = pres.getSlides();
      for (let i = 0; i < targetBookings.length; i++) {
        const map = buildType3PlaceholderMapGs(targetBookings[i]);
        const startIdx = i * perBookingCount;
        const endIdx = startIdx + perBookingCount;
        for (let sIdx = startIdx; sIdx < endIdx && sIdx < allSlides.length; sIdx++) {
          const sl = allSlides[sIdx];
          sl.getShapes().forEach(function(shape) {
            try {
              const tr = shape.getText();
              Object.keys(map).forEach(function(tag) {
                tr.replaceAllText(tag, map[tag]);
              });
            } catch (e) {}
          });
          sl.getTables().forEach(function(table) {
            for (let r = 0; r < table.getNumRows(); r++) {
              for (let c = 0; c < table.getNumColumns(); c++) {
                try {
                  const tr = table.getCell(r, c).getText();
                  Object.keys(map).forEach(function(tag) {
                    tr.replaceAllText(tag, map[tag]);
                  });
                } catch (e) {}
              }
            }
          });
        }
      }

      currentStep = 'slidesapp_save';
      pres.saveAndClose();
    }

    // แปลง Presentation เป็นไฟล์ PDF (ใช้ Drive REST export ก่อน เพื่อลดปัญหา DEADLINE_EXCEEDED)
    currentStep = 'export_pdf';
    let pdfBlob = null;
    try {
      const exportApiRes = UrlFetchApp.fetch(
        'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(workPresId) + '/export?mimeType=' + encodeURIComponent('application/pdf'),
        { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
      );
      if (exportApiRes.getResponseCode() === 200) {
        pdfBlob = exportApiRes.getBlob().setName(baseName + '.pdf');
      }
    } catch (exportApiErr) {
      Logger.log('Drive REST export fallback: ' + exportApiErr);
    }

    if (!pdfBlob) {
      try {
        const exportRes = UrlFetchApp.fetch('https://docs.google.com/presentation/d/' + workPresId + '/export/pdf', {
          headers: { Authorization: 'Bearer ' + token },
          muteHttpExceptions: true
        });
        if (exportRes.getResponseCode() === 200) {
          pdfBlob = exportRes.getBlob().setName(baseName + '.pdf');
        }
      } catch (docsExportErr) {
        Logger.log('Docs export fallback: ' + docsExportErr);
      }
    }

    if (!pdfBlob) {
      pdfBlob = DriveApp.getFileById(workPresId).getAs(MimeType.PDF).setName(baseName + '.pdf');
    }

    const pdfBase64 = opts.includeBase64 !== false ? Utilities.base64Encode(pdfBlob.getBytes()) : '';

    let pdfDriveUrl = '';
    let pdfFileId = '';
    if (opts.savePdfToDrive) {
      currentStep = 'save_pdf_drive';
      const prevFileId = single && opts.replacePreviousSingle ? single.type3PdfFileId : '';
      const thaiYear = getBookingThaiYearGs(single || targetBookings[0]);
      const yearlyFolderId = getOrCreateYearlyPdfFolderGs(opts.folderId, thaiYear);
      const saved = savePdfBlobToTargetFolderGs(pdfBlob, yearlyFolderId, prevFileId);
      pdfDriveUrl = saved.pdfUrl;
      pdfFileId = saved.fileId;

      if (single && pdfFileId) {
        updateBookingPdfColumnsGs(single.id, pdfFileId, pdfDriveUrl);
      }
    }

    cleanupTempDriveFileGs(workPresId, tempFileToTrash);
    workPresId = '';
    tempFileToTrash = null;

    return {
      success: true,
      fileName: baseName + '.pdf',
      pdfBase64: pdfBase64,
      pdfDriveUrl: pdfDriveUrl,
      pdfUrl: pdfDriveUrl,
      fileId: pdfFileId,
      count: targetBookings.length
    };
  } catch (error) {
    cleanupTempDriveFileGs(workPresId, tempFileToTrash);
    const msg = String(error && error.message ? error.message : error);
    const isScriptAuthErr =
      msg.indexOf('คุณไม่ได้รับอนุญาตให้เรียกใช้') !== -1 ||
      msg.indexOf('You do not have permission to call') !== -1 ||
      msg.indexOf('Specified permissions are not sufficient') !== -1 ||
      msg.indexOf('Authorization is required') !== -1;

    const isFileAccessErr =
      msg.indexOf('No item with the given ID') !== -1 ||
      msg.indexOf('permission to access') !== -1 ||
      msg.indexOf('ไม่พบรายการ') !== -1;

    if (isScriptAuthErr) {
      return {
        success: false,
        message: 'Apps Script ยังไม่ได้รับอนุญาตสิทธิ์ Google Drive / Slides\nวิธีแก้ไข:\n1. เปิดหน้าตัวแก้ไขโค้ด Apps Script\n2. ด้านบนเลือกฟังก์ชัน "authorizeGoogleServices" แล้วกดปุ่ม "เรียกใช้ (Run)" และกดยอมรับสิทธิ์\n3. กด "ทำให้ใช้งานได้ (Deploy) > จัดการการทำให้ใช้งานได้ > แก้ไข (ไอคอนดินสอ) > เลือก เวอร์ชันใหม่ > ทำให้ใช้งานได้"\n(ขั้นตอน: ' + currentStep + ' | รายละเอียด: ' + msg + ')'
      };
    }
    if (isFileAccessErr) {
      return {
        success: false,
        message: 'ไม่พบไฟล์แม่แบบ Google Slides หรือบัญชีผู้ติดตั้งไม่มีสิทธิ์เข้าถึงไฟล์นี้ กรุณาแชร์ไฟล์แม่แบบให้บัญชีผู้ดูแลระบบ หรือกดปุ่ม "สร้างแม่แบบมาตรฐานอัตโนมัติ"\n(ขั้นตอน: ' + currentStep + ' | รายละเอียด: ' + msg + ')'
      };
    }
    return { success: false, message: 'ไม่สามารถสร้าง PDF จาก Google Slide ได้ [' + currentStep + ']: ' + msg };
  }
}

function tryAutoGenerateType3PdfGs(bookingId, bookingOverride) {
  try {
    const settings = getSettingsMap();
    const autoEnabled = String(settings.autoGenerateType3Pdf !== undefined ? settings.autoGenerateType3Pdf : 'true').toLowerCase() !== 'false';
    const templateId = extractSlideIdGs(settings.type3SlideTemplateId);
    if (!autoEnabled || !templateId) return null;

    const folderId = extractDriveFolderIdGs(settings.type3PdfFolderId) || DEFAULT_TYPE3_PDF_FOLDER_ID;
    let booking = bookingOverride || null;
    if (!booking) {
      const allBookings = fetchBookings();
      for (let i = 0; i < allBookings.length; i++) {
        if (String(allBookings[i].id) === String(bookingId)) {
          booking = allBookings[i];
          break;
        }
      }
    }
    if (!booking) return null;

    const res = renderAndSaveType3PdfInternal(templateId, [booking], {
      savePdfToDrive: true,
      folderId: folderId,
      replacePreviousSingle: true,
      includeBase64: false
    });
    if (res && res.success) {
      return res;
    }
    Logger.log('tryAutoGenerateType3PdfGs failed: ' + (res && res.message));
    return null;
  } catch (err) {
    Logger.log('tryAutoGenerateType3PdfGs exception: ' + err);
    return null;
  }
}

/**
 * สร้างหรืออัปเดต PDF แบบที่ 3 แบบ Background หลังจากบันทึกคำขอเสร็จแล้ว (ป้องกันการค้างหรือ DEADLINE_EXCEEDED ตอนส่งฟอร์ม)
 */
function ensureBookingType3Pdf(bookingId) {
  try {
    const autoPdf = tryAutoGenerateType3PdfGs(bookingId);
    if (autoPdf && autoPdf.success) {
      return {
        success: true,
        pdfUrl: autoPdf.pdfUrl || '',
        fileId: autoPdf.fileId || ''
      };
    }
    return { success: false, skipped: true };
  } catch (err) {
    return { success: false, message: err && err.message ? err.message : String(err) };
  }
}

/**
 * สำหรับผู้ใช้งานทั่วไปและผู้ดูแล: ดึงเอกสารแบบที่ 3 (PDF) ของคำขอใช้รถมาดู/ดาวน์โหลดในหน้าประวัติและสถานะรถ
 * หากมีไฟล์ใน Drive Folder แล้วจะดึงไฟล์นั้นมาแสดงทันที หากยังไม่มีจะสร้างจากแม่แบบและบันทึกลงโฟลเดอร์ให้อัตโนมัติ
 */
function getBookingType3Pdf(bookingId) {
  let booking = null;
  try {
    const allBookings = fetchBookings();
    for (let i = 0; i < allBookings.length; i++) {
      if (String(allBookings[i].id) === String(bookingId)) {
        booking = allBookings[i];
        break;
      }
    }
    if (!booking) {
      return { success: false, message: 'ไม่พบข้อมูลคำขอใช้รถในระบบ' };
    }

    // 1. หากมีไฟล์ PDF ที่สร้างเก็บไว้ใน Drive แล้ว ให้ดึงไฟล์นั้นมาแสดง (ผ่าน REST API ก่อน เพื่อความเร็ว)
    if (booking.type3PdfFileId) {
      try {
        const token = ScriptApp.getOAuthToken();
        const metaRes = UrlFetchApp.fetch(
          'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(booking.type3PdfFileId) + '?fields=id,name,trashed,webViewLink&supportsAllDrives=true',
          { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
        );
        if (metaRes.getResponseCode() === 200) {
          const meta = JSON.parse(metaRes.getContentText() || '{}');
          if (meta && meta.id && !meta.trashed) {
            const mediaRes = UrlFetchApp.fetch(
              'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(booking.type3PdfFileId) + '?alt=media&supportsAllDrives=true',
              { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true }
            );
            if (mediaRes.getResponseCode() === 200) {
              return {
                success: true,
                fileName: meta.name || ('แบบ3_' + booking.id + '.pdf'),
                pdfBase64: Utilities.base64Encode(mediaRes.getBlob().getBytes()),
                pdfDriveUrl: booking.type3PdfUrl || meta.webViewLink || ('https://drive.google.com/file/d/' + meta.id + '/view'),
                fileId: meta.id,
                booking: booking
              };
            }
          }
        }
      } catch (restReadErr) {
        Logger.log('REST PDF read fallback: ' + restReadErr);
      }

      try {
        const existingFile = DriveApp.getFileById(booking.type3PdfFileId);
        if (!existingFile.isTrashed()) {
          const blob = existingFile.getBlob();
          return {
            success: true,
            fileName: existingFile.getName(),
            pdfBase64: Utilities.base64Encode(blob.getBytes()),
            pdfDriveUrl: booking.type3PdfUrl || existingFile.getUrl(),
            fileId: existingFile.getId(),
            booking: booking
          };
        }
      } catch (readErr) {
        Logger.log('Existing PDF not readable, regenerating: ' + readErr);
      }
    }

    // 2. หากยังไม่มีไฟล์ PDF ให้สร้างอัตโนมัติจากแม่แบบและบันทึกลงโฟลเดอร์เป้าหมาย
    const settings = getSettingsMap();
    const templateId = extractSlideIdGs(settings.type3SlideTemplateId);
    if (!templateId) {
      return {
        success: false,
        code: 'NO_TEMPLATE',
        message: 'ยังไม่ได้ตั้งค่าแม่แบบ Google Slides ในระบบ',
        booking: booking
      };
    }

    const folderId = extractDriveFolderIdGs(settings.type3PdfFolderId) || DEFAULT_TYPE3_PDF_FOLDER_ID;
    const renderRes = renderAndSaveType3PdfInternal(templateId, [booking], {
      savePdfToDrive: true,
      folderId: folderId,
      replacePreviousSingle: true,
      includeBase64: true
    });
    if (renderRes && !renderRes.booking) {
      renderRes.booking = booking;
    }
    return renderRes;
  } catch (err) {
    return {
      success: false,
      message: err && err.message ? err.message : String(err),
      booking: booking
    };
  }
}

function generateType3PdfFromSlide(templateInput, bookingIds, savePdfToDrive, adminPin, folderInput) {
  requireAdmin(adminPin);
  const templateId = extractSlideIdGs(templateInput);
  if (!templateId) {
    return { success: false, message: 'กรุณาระบุลิงก์หรือรหัสแม่แบบ Google Slides ให้ถูกต้อง' };
  }
  const ids = Array.isArray(bookingIds) ? bookingIds : [];
  if (ids.length === 0) {
    return { success: false, message: 'กรุณาเลือกรายการขอใช้รถอย่างน้อย 1 รายการ' };
  }

  const allBookings = fetchBookings();
  const byId = {};
  allBookings.forEach(function(b) { byId[b.id] = b; });
  const targetBookings = ids.map(function(id) { return byId[id]; }).filter(Boolean);
  if (targetBookings.length === 0) {
    return { success: false, message: 'ไม่พบข้อมูลคำขอใช้รถที่เลือกในฐานข้อมูล' };
  }

  const settings = getSettingsMap();
  const folderId = extractDriveFolderIdGs(folderInput) || extractDriveFolderIdGs(settings.type3PdfFolderId) || DEFAULT_TYPE3_PDF_FOLDER_ID;
  const shouldSave = savePdfToDrive === undefined ? true : Boolean(savePdfToDrive);

  return renderAndSaveType3PdfInternal(templateId, targetBookings, {
    savePdfToDrive: shouldSave,
    folderId: folderId,
    replacePreviousSingle: targetBookings.length === 1,
    includeBase64: true
  });
}

// ============================================================================
// JSON RPC API (doPost) สำหรับเชื่อมต่อกับ Vercel React + API Proxy
// ============================================================================

function jsonOutputGs(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function constantTimeEqualsGs(a, b) {
  const s1 = String(a || '');
  const s2 = String(b || '');
  let diff = s1.length ^ s2.length;
  const maxLen = Math.max(s1.length, s2.length);
  for (let i = 0; i < maxLen; i++) {
    const c1 = i < s1.length ? s1.charCodeAt(i) : 0;
    const c2 = i < s2.length ? s2.charCodeAt(i) : 0;
    diff |= (c1 ^ c2);
  }
  return diff === 0;
}

const GAS_RPC_HANDLERS = {
  getInitialData: function(args) { return getInitialData(args[0]); },
  getRealtimeSyncState: function(args) { return getRealtimeSyncState(args[0], args[1]); },
  verifyAdminPin: function(args) { return verifyAdminPin(args[0]); },
  fetchBookings: function() { return fetchBookings(); },
  fetchDrivers: function() { return fetchDrivers(); },
  fetchDriverRatings: function(args) { return fetchDriverRatings(args[0]); },
  fetchPositionVehicles: function() { return fetchPositionVehicles(); },
  fetchCentralVehicles: function() { return fetchCentralVehicles(); },
  fetchMaintenanceLogs: function() { return fetchMaintenanceLogs(); },
  submitBooking: function(args) { return submitBooking(args[0]); },
  updateBooking: function(args) { return updateBooking(args[0], args[1], args[2]); },
  updateBookingTripDetails: function(args) { return updateBookingTripDetails(args[0], args[1], args[2]); },
  updateDriverMileagePublic: function(args) { return updateDriverMileagePublic(args[0], args[1]); },
  cancelBooking: function(args) { return cancelBooking(args[0]); },
  deleteBooking: function(args) { return deleteBooking(args[0], args[1]); },
  bulkDeleteBookings: function(args) { return bulkDeleteBookings(args[0], args[1]); },
  updateBookingStatus: function(args) { return updateBookingStatus(args[0], args[1], args[2], args[3], args[4]); },
  assignDriver: function(args) { return assignDriver(args[0], args[1], args[2], args[3], args[4], args[5]); },
  submitDriver: function(args) { return submitDriver(args[0], args[1]); },
  updateDriver: function(args) { return updateDriver(args[0], args[1], args[2]); },
  deleteDriver: function(args) { return deleteDriver(args[0], args[1]); },
  reorderDrivers: function(args) { return reorderDrivers(args[0], args[1]); },
  rateDriver: function(args) { return rateDriver(args[0], args[1], args[2], args[3], args[4], args[5], args[6]); },
  submitPositionVehicle: function(args) { return submitPositionVehicle(args[0], args[1]); },
  updatePositionVehicle: function(args) { return updatePositionVehicle(args[0], args[1], args[2]); },
  deletePositionVehicle: function(args) { return deletePositionVehicle(args[0], args[1]); },
  submitCentralVehicle: function(args) { return submitCentralVehicle(args[0], args[1]); },
  updateCentralVehicle: function(args) { return updateCentralVehicle(args[0], args[1], args[2]); },
  deleteCentralVehicle: function(args) { return deleteCentralVehicle(args[0], args[1]); },
  submitMaintenanceLog: function(args) { return submitMaintenanceLog(args[0], args[1]); },
  deleteMaintenanceLog: function(args) { return deleteMaintenanceLog(args[0], args[1]); },
  getNotificationSettings: function(args) { return getNotificationSettings(args[0]); },
  saveNotificationSettings: function(args) { return saveNotificationSettings(args[0], args[1]); },
  sendTestNotification: function(args) { return sendTestNotification(args[0], args[1], args[2], args[3], args[4]); },
  sendTestRequesterEmail: function(args) { return sendTestRequesterEmail(args[0], args[1]); },
  saveSlideTemplateId: function(args) { return saveSlideTemplateId(args[0], args[1], args[2], args[3]); },
  createType3SlideTemplate: function(args) { return createType3SlideTemplate(args[0]); },
  generateType3PdfFromSlide: function(args) { return generateType3PdfFromSlide(args[0], args[1], args[2], args[3], args[4]); },
  ensureBookingType3Pdf: function(args) { return ensureBookingType3Pdf(args[0]); },
  getBookingType3Pdf: function(args) { return getBookingType3Pdf(args[0]); },
  checkGasPermissions: function(args) { return checkGasPermissions(args[0]); }
};

function doPost(e) {
  _EXEC_CACHE.clientBaseUrl = '';
  _EXEC_CACHE.settingsMap = null;
  try {
    const rawBody = e && e.postData && e.postData.contents ? String(e.postData.contents) : '';
    if (!rawBody) {
      return jsonOutputGs({ ok: false, error: 'Empty request body' });
    }

    let payload = null;
    try {
      payload = JSON.parse(rawBody);
    } catch (parseErr) {
      return jsonOutputGs({ ok: false, error: 'Invalid JSON payload' });
    }

    if (!payload || typeof payload !== 'object') {
      return jsonOutputGs({ ok: false, error: 'Invalid request payload' });
    }

    const expectedSecret = PropertiesService.getScriptProperties().getProperty('GAS_PROXY_SECRET') || '';
    if (expectedSecret) {
      const providedSecret = String(payload.secret || '');
      if (!constantTimeEqualsGs(providedSecret, expectedSecret)) {
        return jsonOutputGs({ ok: false, error: 'Unauthorized proxy secret' });
      }
    }

    const action = typeof payload.action === 'string' ? payload.action.trim() : '';
    if (!action || !Object.prototype.hasOwnProperty.call(GAS_RPC_HANDLERS, action)) {
      return jsonOutputGs({ ok: false, error: 'Action not allowed: ' + action });
    }

    const args = Array.isArray(payload.args) ? payload.args : [];
    const safeOrigin = sanitizeClientOriginGs(payload.clientOrigin);
    if (safeOrigin) {
      _EXEC_CACHE.clientBaseUrl = safeOrigin;
    }

    const result = GAS_RPC_HANDLERS[action](args);
    return jsonOutputGs({ ok: true, data: result });
  } catch (err) {
    return jsonOutputGs({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  } finally {
    _EXEC_CACHE.clientBaseUrl = '';
    _EXEC_CACHE.settingsMap = null;
  }
}
