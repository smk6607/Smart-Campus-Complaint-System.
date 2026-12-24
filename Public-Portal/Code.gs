/**
 * SMART CAMPUS COMPLAINT MANAGEMENT SYSTEM
 * Backend: Google Apps Script
 * Database: Google Sheets
 *
 * Main spreadsheet:
 * - General_Complaints
 * - IoT_Alerts
 * - Status_History
 *
 * Separate spreadsheet:
 * - Women's Welfare complaints
 */

const CONFIG = {
  GENERAL_SHEET: 'General_Complaints',
  IOT_SHEET: 'IoT_Alerts',
  HISTORY_SHEET: 'Status_History',
  WOMENS_SHEET: 'Womens_Complaints',

  STATUSES: [
    'Submitted',
    'Under Review',
    'In Progress',
    'Resolved',
    'Rejected'
  ]
};

const HEADERS = {
  GENERAL: [
    'Complaint_ID',
    'Timestamp',
    'Name',
    'Email',
    'Category',
    'Location',
    'Subject',
    'Description',
    'Status',
    'Source'
  ],

  WOMENS: [
    'Complaint_ID',
    'Timestamp',
    'Name',
    'Email',
    'Category',
    'Subject',
    'Description',
    'Status'
  ],

  IOT: [
    'Alert_ID',
    'Timestamp',
    'Device_ID',
    'Sensor_Type',
    'Location',
    'Reading',
    'Alert_Message',
    'Status'
  ],

  HISTORY: [
    'Record_ID',
    'Timestamp',
    'Complaint_ID',
    'Old_Status',
    'New_Status',
    'Updated_By'
  ]
};


/* ---------- INITIAL SETUP ---------- */

function setupSystem() {
  const main = SpreadsheetApp.getActiveSpreadsheet();

  if (!main) {
    throw new Error('Open this script from your new Google Sheet.');
  }

  createSheet_(main, CONFIG.GENERAL_SHEET, HEADERS.GENERAL);
  createSheet_(main, CONFIG.IOT_SHEET, HEADERS.IOT);
  createSheet_(main, CONFIG.HISTORY_SHEET, HEADERS.HISTORY);

  const properties = PropertiesService.getScriptProperties();

  let womensId = properties.getProperty('WOMENS_SPREADSHEET_ID');

  if (!womensId) {
    const womens = SpreadsheetApp.create(
      'Smart Campus - Restricted Womens Welfare Records'
    );

    womensId = womens.getId();

    properties.setProperty('WOMENS_SPREADSHEET_ID', womensId);

    createSheet_(
      womens,
      CONFIG.WOMENS_SHEET,
      HEADERS.WOMENS
    );

    Logger.log("Women's Welfare spreadsheet:" + womens.getUrl());
  }

  properties.setProperty(
    'MAIN_SPREADSHEET_ID',
    main.getId()
  );

  Logger.log('Main database ready: ' + main.getUrl());

  return 'System database initialized successfully.';
}


function createSheet_(spreadsheet, name, headers) {
  let sheet = spreadsheet.getSheetByName(name);

  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers]);

    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold');
  }
}


/* ---------- WEB APP ENTRY POINTS ---------- */

function doGet(e) {
  const action = e && e.parameter
    ? e.parameter.action
    : '';

 if (e && e.parameter && e.parameter.portal === 'womens') {
  return HtmlService
    .createHtmlOutputFromFile('womens')
    .setTitle("Women's Welfare Portal")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
  

  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('Smart Campus Complaint System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Request body is missing.');
    }

    const data = JSON.parse(e.postData.contents);

    let result;

    switch (data.action) {
      case 'submitGeneral':
        result = submitGeneral_(data);
        break;

      case 'submitWomens':
        result = submitWomens_(data);
        break;

      case 'iotAlert':
        result = receiveIoTAlert_(data);
        break;

      default:
        throw new Error('Invalid action.');
    }

    return json_(result);

  } catch (error) {
    return json_({
      success: false,
      message: error.message || 'An unexpected error occurred.'
    });
  }
}


/* ---------- GENERAL COMPLAINTS ---------- */

function submitGeneral_(data) {
  const name = clean_(data.name, 100);
  const email = clean_(data.email, 150);
  const category = clean_(data.category, 80);
  const location = clean_(data.location, 150);
  const subject = clean_(data.subject, 150);
  const description = clean_(data.description, 3000);

  validateComplaint_(
    name, email, category, subject, description
  );

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = getMainSheet_(CONFIG.GENERAL_SHEET);
    const id = generateId_('GEN');

    sheet.appendRow([
      id,
      new Date(),
      safeCell_(name),
      safeCell_(email),
      safeCell_(category),
      safeCell_(location),
      safeCell_(subject),
      safeCell_(description),
      'Submitted',
      'Human'
    ]);
    MailApp.sendEmail({
  to: email,
  subject: 'Complaint Submitted Successfully - ' + id,
  body:
    'Dear ' + name + ',\n\n' +
    'Your complaint has been submitted successfully.\n\n' +
    'Complaint ID: ' + id + '\n' +
    'Category: ' + category + '\n' +
    'Subject: ' + subject + '\n' +
    'Status: Submitted\n\n' +
    'Please keep your complaint ID for future tracking.\n\n' +
    'Regards,\nSmart Campus Complaint System\nPDA College of Engineering'
});

    return {
      success: true,
      complaintId: id,
      message: 'Your complaint has been submitted.'
    };

  } finally {
    lock.releaseLock();
  }
}


/* ---------- WOMENS WELFARE COMPLAINTS ---------- */

function submitWomens_(data) {
  const expectedKey = PropertiesService
    .getScriptProperties()
    .getProperty("WOMENS_PORTAL_KEY");

  if (!expectedKey || !data.accessKey ||
      data.accessKey !== expectedKey) {
    throw new Error("Women's Welfare portal authorization failed.");
  }

  const name = clean_(data.name, 100);
  const email = clean_(data.email, 150);
  const category = clean_(data.category, 80);
  const subject = clean_(data.subject, 150);
  const description = clean_(data.description, 3000);

  validateComplaint_(
    name, email, category, subject, description
  );

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = getWomensSheet_();
    const id = generateId_('WW');

    sheet.appendRow([
      id,
      new Date(),
      safeCell_(name),
      safeCell_(email),
      safeCell_(category),
      safeCell_(subject),
      safeCell_(description),
      'Submitted'
    ]);
    SpreadsheetApp.flush();


    return {
      success: true,
      complaintId: id,
      message: 'Your complaint has been submitted securely.'
    };

  } finally {
    lock.releaseLock();
  }
}


/* ---------- IOT ALERTS ---------- */

function receiveIoTAlert_(data) {
  const expectedKey = PropertiesService
    .getScriptProperties()
    .getProperty('IOT_DEVICE_KEY');

  if (!expectedKey || !data.deviceKey ||
      data.deviceKey !== expectedKey) {
    throw new Error('IoT device authorization failed.');
  }

  const deviceId = clean_(data.deviceId, 80);
  const sensorType = clean_(data.sensorType, 50);
  const location = clean_(data.location, 150);
  const reading = clean_(data.reading, 100);
  const message = clean_(data.message, 300);

  if (!deviceId || !sensorType || !message) {
    throw new Error('Required IoT alert fields are missing.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = getMainSheet_(CONFIG.IOT_SHEET);
    const id = generateId_('IOT');

    sheet.appendRow([
      id,
      new Date(),
      safeCell_(deviceId),
      safeCell_(sensorType),
      safeCell_(location),
      safeCell_(reading),
      safeCell_(message),
      'New'
    ]);

    return {
      success: true,
      alertId: id,
      message: 'IoT alert received.'
    };

  } finally {
    lock.releaseLock();
  }
}


/* ---------- COMPLAINT TRACKING ---------- */

function trackComplaint_(id) {
  id = clean_(id, 50).toUpperCase();

  if (!id) {
    throw new Error('Complaint ID is required.');
  }

  // Search only general complaints through the public
  // tracking endpoint. Sensitive complaints are not exposed.
  const sheet = getMainSheet_(CONFIG.GENERAL_SHEET);
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === id) {
      return {
        success: true,
        complaintId: id,
        submittedAt: rows[i][1],
        category: rows[i][4],
        subject: rows[i][6],
        status: rows[i][8]
      };
    }
  }

  return {
    success: false,
    message: 'Complaint not found.'
  };
}


/* ---------- HELPERS ---------- */

function getMainSheet_(name) {
  const id = PropertiesService.getScriptProperties()
    .getProperty('MAIN_SPREADSHEET_ID');

  if (!id) {
    throw new Error('Run setupSystem() first.');
  }

  return SpreadsheetApp.openById(id).getSheetByName(name);
}


function getWomensSheet_() {
  const id = PropertiesService.getScriptProperties()
    .getProperty('WOMENS_SPREADSHEET_ID');

  if (!id) {
    throw new Error("Women's Welfare database not initialized.");
  }

  return SpreadsheetApp.openById(id)
    .getSheetByName(CONFIG.WOMENS_SHEET);
}


function validateComplaint_(name, email, category, subject, description) {
  if (!name || !email || !category || !subject || !description) {
    throw new Error('Please fill in all required fields.');
  }

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error('Please enter a valid email address.');
  }
}


function clean_(value, maxLength) {
  if (value === undefined || value === null) return '';

  return String(value)
    .trim()
    .replace(/[\u0000-\u001F\u007F]/g, '')
    .slice(0, maxLength);
}


// Prevent user-entered text from being interpreted as a formula.
function safeCell_(value) {
  const text = String(value);

  return /^[=+\-@]/.test(text)
    ? "'" + text
    : text;
}


function generateId_(prefix) {
  return prefix + '-' +
    Utilities.formatDate(
      new Date(),
      Session.getScriptTimeZone(),
      'yyyyMMdd-HHmmss'
    ) + '-' +
    Utilities.getUuid().slice(0, 6).toUpperCase();
}


function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
        function testGeneralSubmission() {
  const testData = {
    name: "Test Student",
    email: "test@example.com",
    category: "Maintenance",
    location: "Block A",
    subject: "Test complaint",
    description: "This is a dummy complaint to test the submission system."
  };

  const result = submitGeneral_(testData);

}
function testWomensSubmission() {
  const testData = {
    accessKey: "WW_TEST_2026",
    name: "Test User",
    email: "test@example.com",
    category: "Campus Safety",
    subject: "Test welfare complaint",
    description: "Dummy complaint for backend testing."
  };

  const result = submitWomens_(testData);

  Logger.log(JSON.stringify(result));
}
function diagnoseWomensSheet() {
  const id = PropertiesService.getScriptProperties()
    .getProperty('WOMENS_SPREADSHEET_ID');

  const ss = SpreadsheetApp.openById(id);
  const sheet = ss.getSheetByName(CONFIG.WOMENS_SHEET);

  if (!sheet) {
    throw new Error("Womens_Complaints tab not found!");
  }

  SpreadsheetApp.flush();

  Logger.log("Spreadsheet: " + ss.getName());
  Logger.log("Sheet: " + sheet.getName());
  Logger.log("Last row: " + sheet.getLastRow());
}
function trackComplaint_(id) {
  id = clean_(id, 50).toUpperCase();

  if (!id) {
    throw new Error('Complaint ID is required.');
  }

  // Search only general complaints through the public
  // tracking endpoint. Sensitive complaints are not exposed.
  const sheet = getMainSheet_(CONFIG.GENERAL_SHEET);
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === id) {
      return {
        success: true,
        complaintId: id,
        submittedAt: rows[i][1],
        category: rows[i][4],
        subject: rows[i][6],
        status: rows[i][8]
      };
    }
  }

  return {
    success: false,
    message: 'Complaint not found.'
  };
}
function apiSubmitGeneral(data) {
  try {
    return submitGeneral_(data);
  } catch (error) {
    return {
      success: false,
      message: error.message || 'Submission failed.'
    };
  }
}

function apiTrackComplaint(id) {
  try {
    const result = trackComplaint_(id);

    if (result && result.success &&
        result.submittedAt instanceof Date) {
      result.submittedAt = result.submittedAt.toISOString();
    }

    return result;
  } catch (error) {
    return {
      success: false,
      message: error.message || 'Tracking failed.'
    };
  }
}

function requestWomensOtp(email) {
  email = String(email || '').trim().toLowerCase();

  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error('Please enter a valid email address.');
  }

  const cache = CacheService.getScriptCache();
  const key = Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      email
    )
  );

  if (cache.get('WW_COOLDOWN_' + key)) {
    throw new Error('Please wait one minute before requesting another OTP.');
  }

  const otp = String(Math.floor(100000 + Math.random() * 900000));

  cache.put('WW_OTP_' + key, JSON.stringify({
    otp: otp,
    attempts: 0
  }), 300);

  cache.put('WW_COOLDOWN_' + key, '1', 60);

  MailApp.sendEmail({
    to: email,
    subject: "Women's Welfare Portal - Verification Code",
    body: 'Your verification code is: ' + otp +
      '\n\nThis code expires in 5 minutes. Do not share it with anyone.'
  });

  return {
    success: true,
    message: 'Verification code sent. Please check your email.'
  };
}


function submitWomensWithOtp(data, enteredOtp) {
  data = data || {};

  const email = String(data.email || '').trim().toLowerCase();
  enteredOtp = String(enteredOtp || '').trim();

  const key = Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.SHA_256,
      email
    )
  );

  const cache = CacheService.getScriptCache();
  const cacheKey = 'WW_OTP_' + key;
  const saved = cache.get(cacheKey);

  if (!saved) {
    throw new Error('OTP expired. Please request a new one.');
  }

  const record = JSON.parse(saved);

  if (record.attempts >= 5) {
    cache.remove(cacheKey);
    throw new Error('Too many incorrect attempts. Request a new OTP.');
  }

  if (record.otp !== enteredOtp) {
    record.attempts++;
    cache.put(cacheKey, JSON.stringify(record), 300);
    throw new Error('Incorrect OTP. Please try again.');
  }

  const portalKey = PropertiesService.getScriptProperties()
    .getProperty('WOMENS_PORTAL_KEY');

  if (!portalKey) {
    throw new Error("Women's Welfare portal is not configured.");
  }

  // The secret key stays on the server, never in the webpage.
  data.accessKey = portalKey;

  const result = submitWomens_(data);

  cache.remove(cacheKey);

  return result;
}

function checkWomensAdmin_() {
  const props = PropertiesService.getScriptProperties();
  const allowedEmail = props.getProperty('ADMIN_EMAIL');
  const activeEmail = Session.getActiveUser().getEmail();

  if (!allowedEmail || !activeEmail ||
      activeEmail.toLowerCase() !== allowedEmail.toLowerCase()) {
    throw new Error('Unauthorized access.');
  }

  return activeEmail;
}


function getWomensAdminSheet_() {
  const id = PropertiesService.getScriptProperties()
    .getProperty('WOMENS_SPREADSHEET_ID');

  if (!id) {
    throw new Error("Women's Welfare spreadsheet ID is missing.");
  }

  const ss = SpreadsheetApp.openById(id);
  const sheet = ss.getSheetByName('Womens_Complaints');

  if (!sheet) {
    throw new Error("Womens_Complaints sheet not found.");
  }

  return sheet;
}


function getWomensHistorySheet_(ss) {
  let sheet = ss.getSheetByName('Womens_Status_History');

  if (!sheet) {
    sheet = ss.insertSheet('Womens_Status_History');
    sheet.appendRow([
      'Record_ID',
      'Timestamp',
      'Complaint_ID',
      'Old_Status',
      'New_Status',
      'Updated_By'
    ]);
  }

  return sheet;
}


function getWomensDashboardData() {
  checkWomensAdmin_();

  const sheet = getWomensAdminSheet_();
  const rows = sheet.getDataRange().getValues();

  const complaints = rows.slice(1)
    .filter(row => row[0])
    .map(row => ({
      id: String(row[0]),
      timestamp: row[1] instanceof Date
        ? row[1].toISOString()
        : String(row[1]),
      name: String(row[2]),
      email: String(row[3]),
      category: String(row[4]),
      subject: String(row[5]),
      description: String(row[6]),
      status: String(row[7])
    }));

  return {
    total: complaints.length,
    pending: complaints.filter(c => c.status === 'Submitted').length,
    inProgress: complaints.filter(c => c.status === 'In Progress').length,
    resolved: complaints.filter(c => c.status === 'Resolved').length,
    complaints: complaints
  };
}


function updateWomensComplaintStatus(complaintId, newStatus) {
  const activeEmail = checkWomensAdmin_();

  const validStatuses = [
    'Submitted',
    'In Progress',
    'Resolved'
  ];

  if (!validStatuses.includes(newStatus)) {
    throw new Error('Invalid status.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  let email = '';
  let oldStatus = '';

  try {
    const sheet = getWomensAdminSheet_();
    const ss = sheet.getParent();
    const rows = sheet.getDataRange().getValues();

    let rowNumber = -1;

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(complaintId)) {
        rowNumber = i + 1;
        break;
      }
    }

    if (rowNumber === -1) {
      throw new Error('Complaint not found.');
    }

    oldStatus = String(rows[rowNumber - 1][7]);
    email = String(rows[rowNumber - 1][3]);

    if (oldStatus === newStatus) {
      return {
        success: true,
        message: 'Status is unchanged.',
        emailSent: false
      };
    }

    const history = getWomensHistorySheet_(ss);

    sheet.getRange(rowNumber, 8).setValue(newStatus);

    try {
      history.appendRow([
        Utilities.getUuid(),
        new Date(),
        complaintId,
        oldStatus,
        newStatus,
        activeEmail
      ]);
      SpreadsheetApp.flush();
    } catch (error) {
      sheet.getRange(rowNumber, 8).setValue(oldStatus);
      throw error;
    }

  } finally {
    lock.releaseLock();
  }

  let emailSent = false;

  try {
    MailApp.sendEmail({
      to: email,
      subject: "Women's Welfare Complaint Status Updated",
      body:
        'Your complaint status has been updated.\n\n' +
        'Complaint ID: ' + complaintId + '\n' +
        'Previous Status: ' + oldStatus + '\n' +
        'New Status: ' + newStatus
    });

    emailSent = true;
  } catch (error) {
    console.error('Notification email failed: ' + error.message);
  }

  return {
    success: true,
    emailSent: emailSent,
    message: "Women's Welfare complaint status updated."
  };
}

