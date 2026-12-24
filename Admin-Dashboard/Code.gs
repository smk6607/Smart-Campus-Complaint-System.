
/********** GENERAL ADMIN DASHBOARD **********/

function checkAdmin_() {
  const props = PropertiesService.getScriptProperties();
  const allowedEmail = props.getProperty('ADMIN_EMAIL');
  const activeEmail = Session.getActiveUser().getEmail();

  if (!allowedEmail || !activeEmail ||
      activeEmail.toLowerCase() !== allowedEmail.toLowerCase()) {
    throw new Error('Unauthorized access.');
  }

  return activeEmail;
}


function getAdminDashboardData() {
  checkAdmin_();

  const id = PropertiesService.getScriptProperties()
    .getProperty('MAIN_SPREADSHEET_ID');

  if (!id) throw new Error('Main spreadsheet ID missing.');

  const ss = SpreadsheetApp.openById(id);
  const sheet = ss.getSheetByName('General_Complaints');

  if (!sheet) throw new Error('Complaint sheet not found.');

  const rows = sheet.getDataRange().getValues();

  const complaints = rows.slice(1)
    .filter(row => row[0])
    .map(row => ({
      id: String(row[0]),
      submittedAt: row[1] instanceof Date
        ? row[1].toISOString() : String(row[1]),
      name: String(row[2]),
      email: String(row[3]),
      category: String(row[4]),
      location: String(row[5]),
      subject: String(row[6]),
      description: String(row[7]),
      status: String(row[8])
    }));

  return {
    total: complaints.length,
    pending: complaints.filter(c => c.status === 'Submitted').length,
    inProgress: complaints.filter(c => c.status === 'In Progress').length,
    resolved: complaints.filter(c => c.status === 'Resolved').length,
    complaints: complaints
  };
}


function updateComplaintStatus(complaintId, newStatus) {
  const activeEmail = checkAdmin_();

  if (!['Submitted', 'In Progress', 'Resolved'].includes(newStatus)) {
    throw new Error('Invalid status.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  let email = '';
  let oldStatus = '';

  try {
    const ss = SpreadsheetApp.openById(
      PropertiesService.getScriptProperties()
        .getProperty('MAIN_SPREADSHEET_ID')
    );

    const complaintsSheet = ss.getSheetByName('General_Complaints');
    const historySheet = ss.getSheetByName('Status_History');

    if (!complaintsSheet || !historySheet) {
      throw new Error('Required database sheet not found.');
    }

    const rows = complaintsSheet.getDataRange().getValues();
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

    oldStatus = String(rows[rowNumber - 1][8]);
    email = String(rows[rowNumber - 1][3]);

    if (oldStatus === newStatus) {
      return {
        success: true,
        message: 'Status is unchanged.',
        emailSent: false
      };
    }

    historySheet.appendRow([
      Utilities.getUuid(),
      new Date(),
      complaintId,
      oldStatus,
      newStatus,
      activeEmail
    ]);

    try {
      complaintsSheet.getRange(rowNumber, 9).setValue(newStatus);
      SpreadsheetApp.flush();
    } catch (error) {
      historySheet.deleteRow(historySheet.getLastRow());
      throw error;
    }

  } finally {
    lock.releaseLock();
  }

  let emailSent = false;

  try {
    MailApp.sendEmail({
      to: email,
      subject: 'Complaint Status Updated - ' + complaintId,
      body: 'Your complaint status has been updated.\n\n' +
        'Complaint ID: ' + complaintId + '\n' +
        'Previous Status: ' + oldStatus + '\n' +
        'New Status: ' + newStatus
    });
    emailSent = true;
  } catch (error) {
    console.error(error);
  }

  return {
    success: true,
    emailSent: emailSent,
    message: 'Complaint status updated successfully.'
  };
}


/********** DASHBOARD PAGE ROUTING **********/

function doGet(e) {
  if (e && e.parameter &&
      e.parameter.portal === 'womens-admin') {
    return HtmlService
      .createHtmlOutputFromFile('womens_admin')
      .setTitle("Women's Welfare Admin Dashboard");
  }

  return HtmlService
    .createHtmlOutputFromFile('admin')
    .setTitle('Smart Campus Admin Dashboard');
}


/********** WOMEN'S WELFARE ADMIN DASHBOARD **********/

function checkWomensAdmin_() {
  return checkAdmin_();
}


function getWomensAdminSheet_() {
  const id = PropertiesService.getScriptProperties()
    .getProperty('WOMENS_SPREADSHEET_ID');

  if (!id) {
    throw new Error("Women's Welfare spreadsheet ID missing.");
  }

  const ss = SpreadsheetApp.openById(id);
  const sheet = ss.getSheetByName('Womens_Complaints');

  if (!sheet) {
    throw new Error('Womens_Complaints sheet not found.');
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

  const rows = getWomensAdminSheet_().getDataRange().getValues();

  const complaints = rows.slice(1)
    .filter(row => row[0])
    .map(row => ({
      id: String(row[0]),
      timestamp: row[1] instanceof Date
        ? row[1].toISOString() : String(row[1]),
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

  if (!['Submitted', 'In Progress', 'Resolved'].includes(newStatus)) {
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

    // Women's Welfare status is column 8, array index 7.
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
      body: 'Your complaint status has been updated.\n\n' +
        'Complaint ID: ' + complaintId + '\n' +
        'Previous Status: ' + oldStatus + '\n' +
        'New Status: ' + newStatus
    });

    emailSent = true;
  } catch (error) {
    console.error(error);
  }

  return {
    success: true,
    emailSent: emailSent,
    message: "Women's Welfare status updated."
  };
}
