ï»¿// ====== CONFIGURATION ======
// Portfolio copy: the real spreadsheet IDs and deployment URL are not published.

const MOM_SPREADSHEET_ID = 'PASTE_YOUR_MOM_SPREADSHEET_ID';
const MOM_SHEET_NAME = 'Sheet1';
const SUMMARY_SHEET_NAME = 'Sheet2';
const AGENT_RESPONSES_SHEET_NAME = 'Agent Responses';

const USERS_SPREADSHEET_ID = 'PASTE_YOUR_USERS_SPREADSHEET_ID';
const USERS_SHEET_NAME = 'Sheet1';

// Optional. The deployed web-app URL, used for the "Open MOM Tracker" button in
// reminder / alert emails. Leave blank to send emails without the button link.
const WEB_APP_URL = '';

// ====== REMINDER CONFIGURATION ======
const REMINDER_INTERVAL_HOURS = 12;
const TRIGGER_FREQUENCY_HOURS = 6;

// ====== ROLE CONSTANTS ======
const ROLE_SUPER_ADMIN = 'Super Admin';
const ROLE_SUPERVISOR = 'Supervisor';
const ROLE_AGENT = 'Agent';
// ============================

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('MOM Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ====== HELPER: Convert HTML to clean plain text ======
function htmlToPlainText(html) {
  if (!html) return '';
  var text = String(html);
  
  text = text.replace(/<br\s*\/?>/gi, '\n');
  text = text.replace(/<\/(div|p|h[1-6]|li|tr)>/gi, '\n');
  text = text.replace(/<li[^>]*>/gi, 'â¢ ');
  text = text.replace(/<[^>]>/g, '');
  
  text = text.replace(/&nbsp;/gi, ' ')
             .replace(/&amp;/gi, '&')
             .replace(/&lt;/gi, '<')
             .replace(/&gt;/gi, '>')
             .replace(/&quot;/gi, '"')
             .replace(/&#39;/gi, "'")
             .replace(/&apos;/gi, "'");
  
  text = text.replace(/\n\s*\n\s*\n/g, '\n\n')
             .replace(/[ \t], ' ')
             .trim();
  
  return text;
}

// ====== HELPER: Check if role is admin-level (Super Admin or Supervisor) ======
function isAdminRole(role) {
  return role === ROLE_SUPER_ADMIN || role === ROLE_SUPERVISOR;
}

function getCurrentUserInfo() {
  try {
    const email = Session.getActiveUser().getEmail();
    
    if (!email) {
      return { email: '', name: 'Guest', role: null, bu: '', found: false };
    }
    
    const cache = CacheService.getUserCache();
    const cached = cache.get('userInfo_v3_'  email);
    if (cached) {
      try {
        const info = JSON.parse(cached);
        if (info.found) return info;
      } catch(e) {}
    }
    
    const ss = SpreadsheetApp.openById(USERS_SPREADSHEET_ID);
    const userSheet = ss.getSheetByName(USERS_SHEET_NAME);
    
    if (!userSheet) {
      return { email: email, name: email.split('@')[0], role: null, bu: '', found: false };
    }
    
    const data = userSheet.getDataRange().getValues();
    
    let role = null;
    let name = email.split('@')[0];
    let bu = '';
    let found = false;
    
    for (let i = 1; i < data.length; i) {
      const sheetEmail = String(data[i][0] || '').toLowerCase().trim();
      if (sheetEmail === email.toLowerCase().trim()) {
        name = data[i][1] || name;
        role = data[i][2] || ROLE_AGENT;
        bu = data[i][3] || '';
        found = true;
        break;
      }
    }
    
    const info = { email: email, name: name, role: role, bu: bu, found: found };
    
    if (found) {
      cache.put('userInfo_v3_'  email, JSON.stringify(info), 1800);
    }
    
    return info;
  } catch(err) {
    return { email: '', name: 'Error', role: null, bu: '', found: false, error: err.message };
  }
}

function verifyRoleAccess(selectedRole) {
  const userInfo = getCurrentUserInfo();
  
  if (!userInfo.found) {
    return { 
      success: false, 
      message: 'Your email ('  userInfo.email  ') is not registered. Please contact your administrator.' 
    };
  }
  
  // Login screen button: "Admin" or "User"
  // Real roles: Super Admin, Supervisor, Agent
  
  // If user clicked "Admin" button
  if (selectedRole === 'Admin') {
    if (userInfo.role === ROLE_SUPER_ADMIN || userInfo.role === ROLE_SUPERVISOR) {
      return { 
        success: true, 
        userInfo: { 
          email: userInfo.email, 
          name: userInfo.name, 
          role: userInfo.role,
          bu: userInfo.bu,
          viewMode: 'Admin',
          found: true 
        }
      };
    } else {
      return { 
        success: false, 
        message: 'Access Denied: You do not have Admin privileges. Please login as User.' 
      };
    }
  }
  
  // If user clicked "User" button â Any role can login as User (view their own alerts)
  if (selectedRole === 'User') {
    return { 
      success: true, 
      userInfo: { 
        email: userInfo.email, 
        name: userInfo.name, 
        role: userInfo.role,
        bu: userInfo.bu,
        viewMode: 'User',
        found: true 
      }
    };
  }
  
  return { 
    success: false, 
    message: 'Invalid role selection.' 
  };
}

function getAllUsers() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get('allUsers_v3');
    if (cached) {
      try { return JSON.parse(cached); } catch(e) {}
    }
    
    const ss = SpreadsheetApp.openById(USERS_SPREADSHEET_ID);
    const userSheet = ss.getSheetByName(USERS_SHEET_NAME);
    const data = userSheet.getDataRange().getValues();
    const users = [];
    
    for (let i = 1; i < data.length; i) {
      if (data[i][0] && String(data[i][0]).trim() !== '') {
        users.push({
          email: String(data[i][0]).trim(),
          name: data[i][1] || data[i][0],
          role: data[i][2] || ROLE_AGENT,
          bu: data[i][3] || ''
        });
      }
    }
    
    cache.put('allUsers_v3', JSON.stringify(users), 600);
    return users;
  } catch(err) {
    return [];
  }
}

// ====== NEW: Get users filtered based on current admin's role ======
function getUsersForAdmin() {
  const userInfo = getCurrentUserInfo();
  const allUsers = getAllUsers();
  
  // Super Admin sees all users
  if (userInfo.role === ROLE_SUPER_ADMIN) {
    return allUsers;
  }
  
  // Supervisor sees only agents in their BU
  if (userInfo.role === ROLE_SUPERVISOR) {
    return allUsers.filter(u => 
      u.role === ROLE_AGENT && 
      String(u.bu).trim().toLowerCase() === String(userInfo.bu).trim().toLowerCase()
    );
  }
  
  return [];
}

// ====== NEW: Get BU groups available for current admin ======
function getBUGroupsForAdmin() {
  const userInfo = getCurrentUserInfo();
  // Portfolio copy: replace with your own department / business-unit list. The
  // values here are generic placeholders and match the sample Users sheet.
  const allBUs = ['Finance', 'Operations', 'Sales', 'Support', 'Projects', 'Logistics', 'Retail'];
  
  // Super Admin sees all BUs
  if (userInfo.role === ROLE_SUPER_ADMIN) {
    return allBUs;
  }
  
  // Supervisor sees only their BU
  if (userInfo.role === ROLE_SUPERVISOR && userInfo.bu) {
    return [userInfo.bu];
  }
  
  return [];
}

function getAllRecords(viewMode) {
  const userInfo = getCurrentUserInfo();
  const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MOM_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  if (data.length === 0) {
    return { 
      records: [], 
      userInfo: { 
        email: userInfo.email, 
        name: userInfo.name, 
        role: userInfo.role, 
        bu: userInfo.bu,
        viewMode: viewMode 
      } 
    };
  }
  
  const headers = data.shift();
  
  let records = data.filter(r => r[0] !== '').map((row, index) => {
    let obj = { rowIndex: index  2 };
    headers.forEach((h, i) => {
      if (row[i] instanceof Date) {
        obj[h] = row[i].toISOString();
      } else {
        obj[h] = row[i];
      }
    });
    return obj;
  });
  
  // Filter records based on viewMode  role
  if (viewMode === 'User') {
    // User view: only show own alerts
    records = records.filter(r => 
      String(r['Allocated To']).toLowerCase().trim() === userInfo.email.toLowerCase().trim()
    );
  } else if (viewMode === 'Admin') {
    // Admin view: filter by role
    if (userInfo.role === ROLE_SUPERVISOR) {
      // Supervisor sees only their BU
      records = records.filter(r => 
        String(r['BU Group']).trim().toLowerCase() === String(userInfo.bu).trim().toLowerCase()
      );
    }
    // Super Admin sees all (no filter)
  }
  
  return {
    records: records,
    userInfo: { 
      email: userInfo.email, 
      name: userInfo.name, 
      role: userInfo.role, 
      bu: userInfo.bu,
      viewMode: viewMode 
    }
  };
}

function addRecord(formData) {
  const userInfo = getCurrentUserInfo();
  
  if (!isAdminRole(userInfo.role)) {
    throw new Error('Only Super Admins and Supervisors can create alerts');
  }
  
  if (!formData.buGroup || !formData.alertName || !formData.allocatedTo || formData.allocatedTo.length === 0) {
    throw new Error('Please fill all required fields');
  }
  
  // Supervisor validation: can only create for their own BU
  if (userInfo.role === ROLE_SUPERVISOR) {
    if (String(formData.buGroup).trim().toLowerCase() !== String(userInfo.bu).trim().toLowerCase()) {
      throw new Error('Access Denied: You can only create alerts for your BU Group ('  userInfo.bu  ')');
    }
    
    // Verify all selected users belong to supervisor's BU
    const allUsers = getAllUsers();
    for (let i = 0; i < formData.allocatedTo.length; i) {
      const userEmail = formData.allocatedTo[i];
      const userObj = allUsers.find(u => u.email.toLowerCase() === userEmail.toLowerCase());
      if (!userObj) {
        throw new Error('User not found: '  userEmail);
      }
      if (String(userObj.bu).trim().toLowerCase() !== String(userInfo.bu).trim().toLowerCase()) {
        throw new Error('Access Denied: '  userObj.name  ' does not belong to your BU Group');
      }
    }
  }
  
  const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MOM_SHEET_NAME);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const now = new Date();
  
  const allUsers = getAllUsers();
  const recordsCreated = [];
  
  const cleanDescription = htmlToPlainText(formData.description || '');
  
  const newRows = formData.allocatedTo.map(userEmail => {
    const recordId = Utilities.getUuid().substring(0, 8);
    const userObj = allUsers.find(u => u.email.toLowerCase() === userEmail.toLowerCase());
    
    recordsCreated.push({
      email: userEmail,
      name: userObj ? userObj.name : userEmail.split('@')[0],
      recordId: recordId
    });
    
    return headers.map(h => {
      switch(h) {
        case 'Record ID': return recordId;
        case 'BU Group': return formData.buGroup;
        case 'Alert Name': return formData.alertName;
        case 'Allocated To': return userEmail;
        case 'Designation': return userObj ? userObj.role : ROLE_AGENT;
        case 'Status': return 'FALSE';
        case 'Alert_Created_By': return userInfo.email;
        case 'Alert_Created_On': return now;
        case 'Allocated_By': return userInfo.email;
        case 'Allocated_on': return now;
        case 'Alert_viewed_on': return '';
        case 'Acknowledged_on': return '';
        case 'Date': return now;
        case 'Alert_viewed': return 'FALSE';
        case 'Acknowledged': return 'FALSE';
        case 'Description': return cleanDescription;
        case 'Reminder_Sent': return 'FALSE';
        case 'Reminder_Sent_On': return '';
        default: return '';
      }
    });
  });
  
  const startRow = sheet.getLastRow()  1;
  sheet.getRange(startRow, 1, newRows.length, headers.length).setValues(newRows);
  
  try {
    let summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
    if (!summarySheet) {
      summarySheet = ss.insertSheet(SUMMARY_SHEET_NAME);
      summarySheet.getRange(1, 1, 1, 6).setValues([
        ['Alert_Created_On', 'BU Group', 'Alert Name', 'Discription', '# User Assigned', '# User Acknowledged']
      ]);
      summarySheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#4a90e2').setFontColor('#ffffff');
      summarySheet.setFrozenRows(1);
    }
    
    const summaryRow = [[now, formData.buGroup, formData.alertName, cleanDescription, formData.allocatedTo.length, 0]];
    summarySheet.getRange(summarySheet.getLastRow()  1, 1, 1, 6).setValues(summaryRow);
  } catch(err) {
    Logger.log('Summary error: '  err.message);
  }
  
  try {
    sendAlertEmails(recordsCreated, formData, userInfo);
  } catch(err) {
    Logger.log('Email error: '  err.message);
  }
  
  return { success: true, count: newRows.length };
}

// ====== NEW: Save an agent's message/response to a SEPARATE sheet at acknowledgement time ======
function saveAgentResponse(rowIndex, message) {
  const userInfo = getCurrentUserInfo();
  const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MOM_SHEET_NAME);
  const lastCol = sheet.getLastColumn();
  const allData = sheet.getRange(1, 1, rowIndex, lastCol).getValues();
  const headers = allData[0];
  const row = allData[rowIndex - 1];

  const allocatedToCol = headers.indexOf('Allocated To');
  const allocatedEmail = String(row[allocatedToCol]).toLowerCase().trim();
  const currentEmail = userInfo.email.toLowerCase().trim();

  if (allocatedEmail !== currentEmail) {
    throw new Error('Access Denied: You can only reply to alerts allocated to you!');
  }

  const cleanMessage = String(message || '').trim();
  const now = new Date();

  // --- Save to a dedicated, separate sheet ---
  let respSheet = ss.getSheetByName(AGENT_RESPONSES_SHEET_NAME);
  if (!respSheet) {
    respSheet = ss.insertSheet(AGENT_RESPONSES_SHEET_NAME);
    respSheet.getRange(1, 1, 1, 7).setValues([[
      'Timestamp', 'Record ID', 'BU Group', 'Alert Name', 'Agent Email', 'Agent Name', 'Response'
    ]]);
    respSheet.getRange(1, 1, 1, 7)
      .setFontWeight('bold').setBackground('#4a90e2').setFontColor('#ffffff');
    respSheet.setFrozenRows(1);
  }

  const recordIdCol = headers.indexOf('Record ID');
  const buCol = headers.indexOf('BU Group');
  const alertCol = headers.indexOf('Alert Name');

  respSheet.getRange(respSheet.getLastRow()  1, 1, 1, 7).setValues([[
    now,
    row[recordIdCol],
    row[buCol],
    row[alertCol],
    userInfo.email,
    userInfo.name,
    cleanMessage
  ]]);

  // --- Also mirror the latest message into the main sheet (optional, for display in the app) ---
  let agentRespCol = headers.indexOf('Agent_Response');
  if (agentRespCol === -1) {
    agentRespCol = sheet.getLastColumn(); // append a new column
    sheet.getRange(1, agentRespCol  1).setValue('Agent_Response');
  }
  sheet.getRange(rowIndex, agentRespCol  1).setValue(cleanMessage);

  return { success: true };
}

function updateAlertStatus(rowIndex, field, value) {
  const userInfo = getCurrentUserInfo();
  const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MOM_SHEET_NAME);
  
  const lastCol = sheet.getLastColumn();
  const allData = sheet.getRange(1, 1, rowIndex, lastCol).getValues();
  const headers = allData[0];
  const row = allData[rowIndex - 1];
  
  const allocatedToCol = headers.indexOf('Allocated To');
  const allocatedEmail = String(row[allocatedToCol]).toLowerCase().trim();
  const currentEmail = userInfo.email.toLowerCase().trim();
  
  if (allocatedEmail !== currentEmail) {
    throw new Error('Access Denied: You can only acknowledge alerts allocated to you!');
  }
  
  const now = new Date();
  const viewedCol = headers.indexOf('Alert_viewed')  1;
  const viewedOnCol = headers.indexOf('Alert_viewed_on')  1;
  const ackCol = headers.indexOf('Acknowledged')  1;
  const ackOnCol = headers.indexOf('Acknowledged_on')  1;
  const statusCol = headers.indexOf('Status')  1;
  const buCol = headers.indexOf('BU Group');
  const alertNameCol = headers.indexOf('Alert Name');
  
  let newViewed = row[viewedCol - 1];
  let newAcked = row[ackCol - 1];
  let updates = [];
  
  if (field === 'Alert_viewed') {
    newViewed = value;
    updates.push([viewedCol, value]);
    if (value === 'TRUE' && !row[viewedOnCol - 1]) {
      updates.push([viewedOnCol, now]);
    } else if (value !== 'TRUE') {
      updates.push([viewedOnCol, '']);
    }
  } else if (field === 'Acknowledged') {
    newAcked = value;
    updates.push([ackCol, value]);
    if (value === 'TRUE') {
      updates.push([ackOnCol, now]);
      if (!isTrueValue(row[viewedCol - 1])) {
        newViewed = 'TRUE';
        updates.push([viewedCol, 'TRUE']);
        if (!row[viewedOnCol - 1]) updates.push([viewedOnCol, now]);
      }
    } else {
      updates.push([ackOnCol, '']);
    }
  }
  
  const newStatus = (isTrueValue(newViewed) && isTrueValue(newAcked)) ? 'TRUE' : 'FALSE';
  updates.push([statusCol, newStatus]);
  
  updates.forEach(function(u) {
    sheet.getRange(rowIndex, u[0]).setValue(u[1]);
  });
  
  try {
    updateSummaryAckCountFast(ss, row[buCol], row[alertNameCol]);
  } catch(err) {
    Logger.log('Summary update failed: '  err.message);
  }
  
  return { success: true };
}

function updateSummaryAckCountFast(ss, buGroup, alertName) {
  const summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!summarySheet) return;
  
  const mainSheet = ss.getSheetByName(MOM_SHEET_NAME);
  const mainData = mainSheet.getDataRange().getValues();
  const mainHeaders = mainData[0];
  
  const buCol = mainHeaders.indexOf('BU Group');
  const alertCol = mainHeaders.indexOf('Alert Name');
  const ackCol = mainHeaders.indexOf('Acknowledged');
  
  let ackCount = 0;
  for (let i = 1; i < mainData.length; i) {
    if (String(mainData[i][buCol]).trim() === String(buGroup).trim() && 
        String(mainData[i][alertCol]).trim() === String(alertName).trim() &&
        isTrueValue(mainData[i][ackCol])) {
      ackCount;
    }
  }
  
  const summaryData = summarySheet.getDataRange().getValues();
  for (let i = 1; i < summaryData.length; i) {
    if (String(summaryData[i][1]).trim() === String(buGroup).trim() && 
        String(summaryData[i][2]).trim() === String(alertName).trim()) {
      summarySheet.getRange(i  1, 6).setValue(ackCount);
      return;
    }
  }
}

function deleteRecord(rowIndex) {
  const userInfo = getCurrentUserInfo();
  if (!isAdminRole(userInfo.role)) {
    throw new Error('Only Super Admins and Supervisors can delete records');
  }
  
  const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MOM_SHEET_NAME);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const row = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  const buCol = headers.indexOf('BU Group');
  const alertCol = headers.indexOf('Alert Name');
  const buGroup = row[buCol];
  const alertName = row[alertCol];
  
  // Supervisor can only delete their own BU alerts
  if (userInfo.role === ROLE_SUPERVISOR) {
    if (String(buGroup).trim().toLowerCase() !== String(userInfo.bu).trim().toLowerCase()) {
      throw new Error('Access Denied: You can only delete alerts from your BU Group ('  userInfo.bu  ')');
    }
  }
  
  sheet.deleteRow(rowIndex);
  
  try {
    updateSummaryAfterDeleteFast(ss, buGroup, alertName);
  } catch(err) {
    Logger.log('Error: '  err.message);
  }
  
  return { success: true };
}

function deleteMultipleRecords(rowIndices) {
  const userInfo = getCurrentUserInfo();
  if (!isAdminRole(userInfo.role)) {
    throw new Error('Only Super Admins and Supervisors can delete records');
  }
  
  if (!rowIndices || rowIndices.length === 0) {
    throw new Error('No records selected');
  }
  
  const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MOM_SHEET_NAME);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  
  rowIndices.sort((a, b) => b - a);
  
  const deletedInfo = [];
  
  // Supervisor validation: verify all selected rows belong to their BU
  if (userInfo.role === ROLE_SUPERVISOR) {
    for (let i = 0; i < rowIndices.length; i) {
      const rowIndex = rowIndices[i];
      const row = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
      const buCol = headers.indexOf('BU Group');
      const rowBU = row[buCol];
      if (String(rowBU).trim().toLowerCase() !== String(userInfo.bu).trim().toLowerCase()) {
        throw new Error('Access Denied: One or more selected alerts do not belong to your BU Group ('  userInfo.bu  ')');
      }
    }
  }
  
  rowIndices.forEach(rowIndex => {
    const row = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];
    const buCol = headers.indexOf('BU Group');
    const alertCol = headers.indexOf('Alert Name');
    deletedInfo.push({
      buGroup: row[buCol],
      alertName: row[alertCol]
    });
    sheet.deleteRow(rowIndex);
  });
  
  deletedInfo.forEach(info => {
    try {
      updateSummaryAfterDeleteFast(ss, info.buGroup, info.alertName);
    } catch(err) {
      Logger.log('Summary update failed: '  err.message);
    }
  });
  
  return { success: true, count: rowIndices.length };
}

function updateSummaryAfterDeleteFast(ss, buGroup, alertName) {
  const summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!summarySheet) return;
  
  const mainSheet = ss.getSheetByName(MOM_SHEET_NAME);
  const mainData = mainSheet.getDataRange().getValues();
  const mainHeaders = mainData[0];
  
  const buCol = mainHeaders.indexOf('BU Group');
  const alertCol = mainHeaders.indexOf('Alert Name');
  const ackCol = mainHeaders.indexOf('Acknowledged');
  
  let assignedCount = 0;
  let ackCount = 0;
  for (let i = 1; i < mainData.length; i) {
    if (String(mainData[i][buCol]).trim() === String(buGroup).trim() && 
        String(mainData[i][alertCol]).trim() === String(alertName).trim()) {
      assignedCount;
      if (isTrueValue(mainData[i][ackCol])) ackCount;
    }
  }
  
  const summaryData = summarySheet.getDataRange().getValues();
  for (let i = 1; i < summaryData.length; i) {
    if (String(summaryData[i][1]).trim() === String(buGroup).trim() && 
        String(summaryData[i][2]).trim() === String(alertName).trim()) {
      if (assignedCount === 0) {
        summarySheet.deleteRow(i  1);
      } else {
        summarySheet.getRange(i  1, 5).setValue(assignedCount);
        summarySheet.getRange(i  1, 6).setValue(ackCount);
      }
      return;
    }
  }
}

function isTrueValue(v) {
  return v === true || v === 'TRUE' || v === 'true' || v === 'Y' || v === 'y';
}

function getBUStats() {
  const userInfo = getCurrentUserInfo();
  const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MOM_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) {
    return { total: 0, buStats: [], overallStats: { acknowledged: 0, pending: 0, viewed: 0 } };
  }
  
  const headers = data.shift();
  const buCol = headers.indexOf('BU Group');
  const viewedCol = headers.indexOf('Alert_viewed');
  const ackCol = headers.indexOf('Acknowledged');
  const allocatedToCol = headers.indexOf('Allocated To');
  
  let records = data.filter(r => r[0] !== '');
  
  // Role-based filtering for dashboard
  if (userInfo.role === ROLE_AGENT) {
    // Agent sees only own alerts
    records = records.filter(r => 
      String(r[allocatedToCol]).toLowerCase().trim() === userInfo.email.toLowerCase().trim()
    );
  } else if (userInfo.role === ROLE_SUPERVISOR) {
    // Supervisor sees only their BU
    records = records.filter(r => 
      String(r[buCol]).trim().toLowerCase() === String(userInfo.bu).trim().toLowerCase()
    );
  }
  // Super Admin sees all (no filter)
  
  const buMap = {};
  let totalAck = 0, totalPending = 0, totalViewed = 0;
  
  records.forEach(row => {
    const bu = String(row[buCol] || 'Unknown').trim();
    const isAck = isTrueValue(row[ackCol]);
    const isViewed = isTrueValue(row[viewedCol]);
    
    if (!buMap[bu]) {
      buMap[bu] = { total: 0, acknowledged: 0, pending: 0, viewed: 0 };
    }
    
    buMap[bu].total;
    if (isAck) { buMap[bu].acknowledged; totalAck; }
    else { buMap[bu].pending; totalPending; }
    if (isViewed) { buMap[bu].viewed; totalViewed; }
  });
  
  const buStats = Object.keys(buMap).map(bu => ({
    bu: bu,
    total: buMap[bu].total,
    acknowledged: buMap[bu].acknowledged,
    pending: buMap[bu].pending,
    viewed: buMap[bu].viewed,
    completionRate: buMap[bu].total > 0 ? ((buMap[bu].acknowledged / buMap[bu].total) * 100).toFixed(1) : 0
  })).sort((a, b) => b.total - a.total);
  
  return {
    total: records.length,
    buStats: buStats,
    overallStats: { acknowledged: totalAck, pending: totalPending, viewed: totalViewed }
  };
}

function rebuildSummaryFromExisting() {
  const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
  const mainSheet = ss.getSheetByName(MOM_SHEET_NAME);
  let summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  
  if (!summarySheet) {
    summarySheet = ss.insertSheet(SUMMARY_SHEET_NAME);
  }
  
  summarySheet.clear();
  summarySheet.getRange(1, 1, 1, 6).setValues([
    ['Alert_Created_On', 'BU Group', 'Alert Name', 'Discription', '# User Assigned', '# User Acknowledged']
  ]);
  summarySheet.getRange(1, 1, 1, 6)
    .setFontWeight('bold')
    .setBackground('#4a90e2')
    .setFontColor('#ffffff');
  summarySheet.setFrozenRows(1);
  
  const data = mainSheet.getDataRange().getValues();
  const headers = data.shift();
  
  const buCol = headers.indexOf('BU Group');
  const alertCol = headers.indexOf('Alert Name');
  const descCol = headers.indexOf('Description');
  const createdCol = headers.indexOf('Alert_Created_On');
  const ackCol = headers.indexOf('Acknowledged');
  
  const grouped = {};
  data.forEach(row => {
    if (!row[buCol] || !row[alertCol]) return;
    const key = String(row[buCol]).trim()  '|'  String(row[alertCol]).trim();
    
    if (!grouped[key]) {
      grouped[key] = {
        createdOn: row[createdCol],
        bu: row[buCol],
        alertName: row[alertCol],
        description: descCol !== -1 ? row[descCol] : '',
        assigned: 0,
        acknowledged: 0
      };
    }
    grouped[key].assigned;
    if (isTrueValue(row[ackCol])) grouped[key].acknowledged;
  });
  
  const summaryRows = Object.values(grouped)
    .sort((a, b) => new Date(b.createdOn) - new Date(a.createdOn))
    .map(g => [g.createdOn, g.bu, g.alertName, g.description, g.assigned, g.acknowledged]);
  
  if (summaryRows.length > 0) {
    summarySheet.getRange(2, 1, summaryRows.length, 6).setValues(summaryRows);
  }
  
  Logger.log('Rebuilt '  summaryRows.length  ' rows');
  return summaryRows.length;
}

function clearAllCache() {
  const scriptCache = CacheService.getScriptCache();
  scriptCache.removeAll(['allUsers', 'allUsers_v2', 'allUsers_v3']);
  
  const userCache = CacheService.getUserCache();
  const email = Session.getActiveUser().getEmail();
  userCache.remove('userInfo_'  email);
  userCache.remove('userInfo_v3_'  email);
  
  Logger.log('Cache cleared');
  return 'Done';
}

function debugUserLookup() {
  const email = Session.getActiveUser().getEmail();
  Logger.log('Email: '  email);
  const info = getCurrentUserInfo();
  Logger.log('Result: '  JSON.stringify(info));
}

function cleanExistingDescriptions() {
  const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MOM_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  
  const descCol = headers.indexOf('Description');
  if (descCol === -1) {
    Logger.log('Description column not found');
    return 0;
  }
  
  let cleaned = 0;
  for (let i = 1; i < data.length; i) {
    const original = data[i][descCol];
    if (original && String(original).indexOf('<') !== -1) {
      sheet.getRange(i  1, descCol  1).setValue(htmlToPlainText(original));
      cleaned;
    }
  }
  
  const summarySheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (summarySheet) {
    const summaryData = summarySheet.getDataRange().getValues();
    for (let i = 1; i < summaryData.length; i) {
      const original = summaryData[i][3];
      if (original && String(original).indexOf('<') !== -1) {
        summarySheet.getRange(i  1, 4).setValue(htmlToPlainText(original));
      }
    }
  }
  
  Logger.log('Cleaned '  cleaned  ' rows in Sheet1');
  return cleaned;
}

// ====== EMAIL NOTIFICATION FUNCTIONS ======

function sendAlertEmails(recordsCreated, formData, adminInfo) {
  recordsCreated.forEach(function(record) {
    try {
      const subject = ' New MOM Alert: '  formData.alertName  ' - '  formData.buGroup;
      const htmlBody = buildEmailHtml(record, formData, adminInfo);
      
      MailApp.sendEmail({
        to: record.email,
        subject: subject,
        htmlBody: htmlBody,
        name: 'MOM Tracker'
      });
      
      Logger.log('â Email sent to: '  record.email);
    } catch(err) {
      Logger.log('â Email failed for '  record.email  ': '  err.message);
    }
  });
}

function buildEmailHtml(record, formData, adminInfo) {
  const appLink = WEB_APP_URL || '#';
  const description = formData.description || 'No description provided.';
  const createdOn = new Date().toLocaleString('en-GB', {
    day: '2-digit', month: '2-digit', year: 'numeric',
    hour: '2-digit', minute: '2-digit'
  });
  
  return `
<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Arial, sans-serif; background-color: #f4f6f8;">
  <table width="100%" cellpadding="0" cellspacing="0" style="background-color: #f4f6f8; padding: 30px 0;">
    <tr>
      <td align="center">
        <table width="600" cellpadding="0" cellspacing="0" style="background-color: #ffffff; border-radius: 12px; overflow: hidden; box-shadow: 0 4px 20px rgba(0,0,0,0.08);">
          
          <tr>
            <td style="background: linear-gradient(135deg, #4a90e2 0%, #357abd 100%); padding: 30px 40px; text-align: center;">
              <div style="color: #ffffff; font-size: 28px; font-weight: 700; margin-bottom: 8px;">ð New MOM Alert</div>
              <div style="color: #ffffff; font-size: 14px; opacity: 0.95;">Action Required</div>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 30px 40px 10px 40px;">
              <p style="color: #2c3e50; font-size: 16px; margin: 0 0 10px 0;">Hello <strong>${record.name}</strong>,</p>
              <p style="color: #555; font-size: 14px; line-height: 1.6; margin: 0;">You have been assigned a new MOM alert by <strong>${adminInfo.name}</strong>. Please review the details below and acknowledge.</p>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 20px 40px;">
              <div style="background: linear-gradient(135deg, #4a90e2 0%, #357abd 100%); border-radius: 10px; padding: 20px; border-left: 5px solid #f0ad4e;">
                <div style="color: #ffffff; font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 1.5px; margin-bottom: 10px; opacity: 0.95;"> Message from Admin</div>
                <div style="color: #ffffff; font-size: 15px; line-height: 1.6; background: rgba(0,0,0,0.18); padding: 14px 16px; border-radius: 6px;">${description}</div>
              </div>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 20px 40px;">
              <div style="color: #888; font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 1px; margin-bottom: 12px; padding-bottom: 8px; border-bottom: 1px solid #e0e0e0;">ð Alert Details</div>
              
              <table width="100%" cellpadding="0" cellspacing="0" style="border-collapse: collapse;">
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; width: 35%;">Record ID</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; font-weight: 500;">${record.recordId}</td>
                </tr>
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; border-top: 1px solid #f0f0f0;">BU Group</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; font-weight: 500; border-top: 1px solid #f0f0f0;">
                    <span style="background: #4a90e2; color: #fff; padding: 4px 10px; border-radius: 12px; font-size: 12px;">${formData.buGroup}</span>
                  </td>
                </tr>
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; border-top: 1px solid #f0f0f0;">Alert Name</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; font-weight: 600; border-top: 1px solid #f0f0f0;">${formData.alertName}</td>
                </tr>
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; border-top: 1px solid #f0f0f0;">Created By</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; border-top: 1px solid #f0f0f0;">${adminInfo.name}</td>
                </tr>
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; border-top: 1px solid #f0f0f0;">Created On</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; border-top: 1px solid #f0f0f0;">${createdOn}</td>
                </tr>
              </table>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 20px 40px 30px 40px; text-align: center;">
              <a href="${appLink}" style="display: inline-block; background: #5cb85c; color: #ffffff; padding: 16px 40px; text-decoration: none; border-radius: 8px; font-weight: 600; font-size: 15px; box-shadow: 0 4px 12px rgba(92, 184, 92, 0.3);">
                â Open MOM Tracker to Acknowledge
              </a>
              <p style="color: #888; font-size: 12px; margin: 15px 0 0 0;">Click the button above to view and acknowledge this alert</p>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 0 40px 30px 40px;">
              <div style="background: #fff8e1; border-left: 4px solid #f0ad4e; padding: 15px; border-radius: 4px;">
                <div style="color: #5d4037; font-size: 13px; font-weight: 600; margin-bottom: 8px;">ð How to Acknowledge:</div>
                <ol style="color: #555; font-size: 13px; margin: 0; padding-left: 20px; line-height: 1.8;">
                  <li>Click the green button above to open MOM Tracker</li>
                  <li>Login as <strong>User</strong></li>
                  <li>Find this alert (Record ID: <strong>${record.recordId}</strong>)</li>
                  <li>Read the description carefully</li>
                  <li>Click <strong>"I Have Read & Acknowledge This Alert"</strong></li>
                </ol>
              </div>
            </td>
          </tr>
          
          <tr>
            <td style="background: #f4f6f8; padding: 20px 40px; text-align: center; border-top: 1px solid #e0e0e0;">
              <p style="color: #888; font-size: 11px; margin: 0; line-height: 1.6;">
                This is an automated notification from <strong>MOM Tracker</strong>.<br>
                Please do not reply to this email.
              </p>
            </td>
          </tr>
          
        </table>
      </td>
    </tr>
  </table>
</body>
</html>
  `;
}

// âââââââââââââââââââââââââââââââââââââââââââââââââââââââââââââââââââ
// REMINDER SYSTEM FUNCTIONS
// âââââââââââââââââââââââââââââââââââââââââââââââââââââââââââââââââââ

function sendPendingReminders() {
  try {
    Logger.log('ð Starting reminder check at: '  new Date());
    
    const ss = SpreadsheetApp.openById(MOM_SPREADSHEET_ID);
    const sheet = ss.getSheetByName(MOM_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      Logger.log('No records found. Exiting.');
      return;
    }
    
    const headers = data[0];
    const now = new Date();
    
    const recordIdCol = headers.indexOf('Record ID');
    const buCol = headers.indexOf('BU Group');
    const alertNameCol = headers.indexOf('Alert Name');
    const allocatedToCol = headers.indexOf('Allocated To');
    const ackCol = headers.indexOf('Acknowledged');
    const createdByCol = headers.indexOf('Alert_Created_By');
    const createdOnCol = headers.indexOf('Alert_Created_On');
    const descCol = headers.indexOf('Description');
    const reminderSentCol = headers.indexOf('Reminder_Sent');
    const reminderSentOnCol = headers.indexOf('Reminder_Sent_On');
    
    if (reminderSentCol === -1 || reminderSentOnCol === -1) {
      Logger.log('â Reminder columns not found.');
      return;
    }
    
    const allUsers = getAllUsers();
    let remindersSent = 0;
    let checked = 0;
    
    for (let i = 1; i < data.length; i) {
      const row = data[i];
      
      if (!row[recordIdCol]) continue;
      
      const isAcknowledged = isTrueValue(row[ackCol]);
      if (isAcknowledged) continue;
      
      checked;
      
      const createdOn = row[createdOnCol];
      if (!(createdOn instanceof Date)) continue;
      
      const hoursSinceCreation = (now - createdOn) / (1000 * 60 * 60);
      
      if (hoursSinceCreation < REMINDER_INTERVAL_HOURS) continue;
      
      const lastReminderOn = row[reminderSentOnCol];
      let shouldSendReminder = false;
      
      if (!lastReminderOn || lastReminderOn === '') {
        shouldSendReminder = true;
      } else if (lastReminderOn instanceof Date) {
        const hoursSinceLastReminder = (now - lastReminderOn) / (1000 * 60 * 60);
        if (hoursSinceLastReminder >= REMINDER_INTERVAL_HOURS) {
          shouldSendReminder = true;
        }
      }
      
      if (!shouldSendReminder) continue;
      
      const userEmail = String(row[allocatedToCol]).trim();
      const userObj = allUsers.find(u => u.email.toLowerCase() === userEmail.toLowerCase());
      const userName = userObj ? userObj.name : userEmail.split('@')[0];
      
      const adminEmail = String(row[createdByCol] || '').trim();
      const adminObj = allUsers.find(u => u.email.toLowerCase() === adminEmail.toLowerCase());
      const adminName = adminObj ? adminObj.name : adminEmail.split('@')[0];
      
      const reminderData = {
        recordId: row[recordIdCol],
        userName: userName,
        userEmail: userEmail,
        buGroup: row[buCol],
        alertName: row[alertNameCol],
        description: row[descCol] || 'No description provided.',
        adminName: adminName,
        createdOn: createdOn,
        hoursOverdue: Math.floor(hoursSinceCreation)
      };
      
      try {
        const subject = 'â ï¸ REMINDER: Action Pending - '  reminderData.alertName  ' ('  reminderData.buGroup  ')';
        const htmlBody = buildReminderEmailHtml(reminderData);
        
        MailApp.sendEmail({
          to: userEmail,
          subject: subject,
          htmlBody: htmlBody,
          name: 'MOM Tracker - Reminder'
        });
        
        sheet.getRange(i  1, reminderSentCol  1).setValue('TRUE');
        sheet.getRange(i  1, reminderSentOnCol  1).setValue(now);
        
        remindersSent;
        Logger.log('â Reminder sent to: '  userEmail  ' for Record ID: '  reminderData.recordId);
      } catch(err) {
        Logger.log('â Failed to send reminder to '  userEmail  ': '  err.message);
      }
    }
    
    Logger.log('ð Reminder check complete. Checked: '  checked  ' | Sent: '  remindersSent);
    return { checked: checked, sent: remindersSent };
    
  } catch(err) {
    Logger.log('â ERROR in sendPendingReminders: '  err.message);
    throw err;
  }
}

function buildReminderEmailHtml(data) {
  const appLink = WEB_APP_URL || '#';
  const createdOnFormatted = data.createdOn.toLocaleString('en-GB', {
    day: '2-digit', month: '2-digit', year: 'numeric',
    hour: '2-digit', minute: '2-digit'
  });
  
  const descriptionHTML = String(data.description || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\n/g, '<br>');
  
  return `
<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
</head>
<body style="margin: 0; padding: 0; font-family: 'Segoe UI', Arial, sans-serif; background-color: #f4f6f8;">
  <table width="100%" cellpadding="0" cellspacing="0" style="background-color: #f4f6f8; padding: 30px 0;">
    <tr>
      <td align="center">
        <table width="600" cellpadding="0" cellspacing="0" style="background-color: #ffffff; border-radius: 12px; overflow: hidden; box-shadow: 0 4px 20px rgba(0,0,0,0.08);">
          
          <tr>
            <td style="background: linear-gradient(135deg, #d9534f 0%, #c9302c 100%); padding: 30px 40px; text-align: center;">
              <div style="color: #ffffff; font-size: 32px; font-weight: 700; margin-bottom: 8px;">â ï¸ REMINDER</div>
              <div style="color: #ffffff; font-size: 16px; opacity: 0.95; font-weight: 600;">Action Pending â Please Acknowledge</div>
            </td>
          </tr>
          
          <tr>
            <td style="background: #fff3cd; padding: 15px 40px; border-bottom: 1px solid #ffc107;">
              <div style="color: #856404; font-size: 14px; font-weight: 600; text-align: center;">
                ð This alert has been pending for <strong>${data.hoursOverdue} hours</strong>
              </div>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 30px 40px 10px 40px;">
              <p style="color: #2c3e50; font-size: 16px; margin: 0 0 10px 0;">Hello <strong>${data.userName}</strong>,</p>
              <p style="color: #555; font-size: 14px; line-height: 1.6; margin: 0;">
                You have <strong style="color: #d9534f;">NOT yet acknowledged</strong> an alert assigned to you by <strong>${data.adminName}</strong>. 
                Please take action immediately.
              </p>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 20px 40px;">
              <div style="background: linear-gradient(135deg, #f0ad4e 0%, #ec971f 100%); border-radius: 10px; padding: 20px; border-left: 5px solid #d9534f;">
                <div style="color: #ffffff; font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 1.5px; margin-bottom: 10px; opacity: 0.95;">ð Original Message from Admin</div>
                <div style="color: #ffffff; font-size: 15px; line-height: 1.6; background: rgba(0,0,0,0.18); padding: 14px 16px; border-radius: 6px;">${descriptionHTML}</div>
              </div>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 20px 40px;">
              <div style="color: #888; font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 1px; margin-bottom: 12px; padding-bottom: 8px; border-bottom: 1px solid #e0e0e0;">ð Alert Details</div>
              
              <table width="100%" cellpadding="0" cellspacing="0" style="border-collapse: collapse;">
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; width: 35%;">Record ID</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; font-weight: 500;">${data.recordId}</td>
                </tr>
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; border-top: 1px solid #f0f0f0;">BU Group</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; font-weight: 500; border-top: 1px solid #f0f0f0;">
                    <span style="background: #d9534f; color: #fff; padding: 4px 10px; border-radius: 12px; font-size: 12px;">${data.buGroup}</span>
                  </td>
                </tr>
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; border-top: 1px solid #f0f0f0;">Alert Name</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; font-weight: 600; border-top: 1px solid #f0f0f0;">${data.alertName}</td>
                </tr>
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; border-top: 1px solid #f0f0f0;">Assigned By</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; border-top: 1px solid #f0f0f0;">${data.adminName}</td>
                </tr>
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; border-top: 1px solid #f0f0f0;">Originally Sent On</td>
                  <td style="padding: 10px 0; color: #2c3e50; font-size: 14px; border-top: 1px solid #f0f0f0;">${createdOnFormatted}</td>
                </tr>
                <tr>
                  <td style="padding: 10px 0; color: #888; font-size: 13px; border-top: 1px solid #f0f0f0;">Status</td>
                  <td style="padding: 10px 0; font-size: 14px; font-weight: 700; color: #d9534f; border-top: 1px solid #f0f0f0;">â³ PENDING ACKNOWLEDGMENT</td>
                </tr>
              </table>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 20px 40px 30px 40px; text-align: center;">
              <a href="${appLink}" style="display: inline-block; background: #d9534f; color: #ffffff; padding: 16px 40px; text-decoration: none; border-radius: 8px; font-weight: 700; font-size: 15px; box-shadow: 0 4px 12px rgba(217, 83, 79, 0.4); text-transform: uppercase;">
                â¡ Acknowledge Now
              </a>
              <p style="color: #888; font-size: 12px; margin: 15px 0 0 0;">Click the button above to open MOM Tracker & acknowledge</p>
            </td>
          </tr>
          
          <tr>
            <td style="padding: 0 40px 30px 40px;">
              <div style="background: #f8d7da; border-left: 4px solid #d9534f; padding: 15px; border-radius: 4px;">
                <div style="color: #721c24; font-size: 13px; font-weight: 600; margin-bottom: 8px;">ð¨ Important:</div>
                <p style="color: #721c24; font-size: 13px; margin: 0; line-height: 1.6;">
                  You will continue receiving reminder emails every <strong>12 hours</strong> until you acknowledge this alert. 
                  Please log in to MOM Tracker and complete the action to stop receiving these reminders.
                </p>
              </div>
            </td>
          </tr>
          
          <tr>
            <td style="background: #f4f6f8; padding: 20px 40px; text-align: center; border-top: 1px solid #e0e0e0;">
              <p style="color: #888; font-size: 11px; margin: 0; line-height: 1.6;">
                This is an automated reminder from <strong>MOM Tracker</strong>.<br>
                Please do not reply to this email.
              </p>
            </td>
          </tr>
          
        </table>
      </td>
    </tr>
  </table>
</body>
</html>
  `;
}

function setupReminderTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'sendPendingReminders') {
      ScriptApp.deleteTrigger(trigger);
      Logger.log('Deleted existing trigger');
    }
  });
  
  ScriptApp.newTrigger('sendPendingReminders')
    .timeBased()
    .everyHours(TRIGGER_FREQUENCY_HOURS)
    .create();
  
  Logger.log('â Trigger created! sendPendingReminders will run every '  TRIGGER_FREQUENCY_HOURS  ' hours.');
  return 'Trigger setup complete. Reminders will now run automatically every '  TRIGGER_FREQUENCY_HOURS  ' hours.';
}

function deleteAllTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  let deleted = 0;
  triggers.forEach(function(trigger) {
    ScriptApp.deleteTrigger(trigger);
    deleted;
  });
  Logger.log('Deleted '  deleted  ' trigger(s)');
  return 'Deleted '  deleted  ' trigger(s)';
}

function testReminderCheck() {
  Logger.log('=== MANUAL TEST: Reminder Check ===');
  const result = sendPendingReminders();
  Logger.log('Test Result: '  JSON.stringify(result));
  return result;
}
