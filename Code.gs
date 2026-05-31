
const ATTACHMENT_FOLDER_ID = '1hBxLonvNMPbHNxq5xPTM3sWOy12ieavq'; 



// ════════════════════════════════════════════════════════════════
// CORE WEB SERVER ROUTING
// ════════════════════════════════════════════════════════════════
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('OneStop GatePass Matrix Suite')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ════════════════════════════════════════════════════════════════
// AUTHENTICATION LOGIC
// ════════════════════════════════════════════════════════════════
function handleLogin(username, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Users');
    if (!sheet) return { success: false, message: 'Configuration error: Users sheet not found.' };
    
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0].toString().trim().toLowerCase() === username.trim().toLowerCase() && 
          data[i][1].toString() === password.toString()) {
        return {
          success: true,
          user: {
            username: data[i][0],
            name: data[i][2],
            role: data[i][3] // Admin, Supervisor, Security
          }
        };
      }
    }
    return { success: false, message: 'Invalid username or credentials.' };
  } catch (err) {
    return { success: false, message: 'Database Error: ' + err.toString() };
  }
}

// ════════════════════════════════════════════════════════════════
// FETCH REAL-TIME METRICS & AGGREGATE LEDGER (FIXED NAME)
// ════════════════════════════════════════════════════════════════
function fetchMatrixPackage() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const passSheet = ss.getSheetByName('GatePasses');
    
    if (!passSheet) return { success: false, message: 'GatePasses database sheet missing.' };
    
    const passData = passSheet.getDataRange().getValues();
    const headers = passData[0];
    const records = [];
    
    // Map sheet rows to JSON Objects
    for (let i = 1; i < passData.length; i++) {
      let rec = {};
      headers.forEach((head, index) => {
        let val = passData[i][index];
        if (val instanceof Date) {
          val = Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
        }
        rec[head] = val;
      });
      records.push(rec);
    }
    
    // Calculate Live Metrics
    const metrics = {
      inTotal: 0, inConfirmed: 0, inPending: 0,
      outTotal: 0, outConfirmed: 0,
      rejectedTotal: 0,
      rtbMatIn: 0, nrtbMatIn: 0,
      rtbMatOut: 0, nrtbMatOut: 0,
      rtbEquipOut: 0, nrtbEquipOut: 0,
      visitorsIn: 0, vehiclesIn: 0
    };

    records.forEach(r => {
      const status = (r.Status || '').toUpperCase();
      const dir = (r.Direction || '').toUpperCase();
      const type = r.PassType || '';

      if (dir === 'IN') {
        metrics.inTotal++;
        if (status === 'CONFIRMED' || status === 'APPROVED') metrics.inConfirmed++;
        if (status === 'PENDING') metrics.inPending++;
        if (type.includes('Material') && type.includes('Returnable')) metrics.rtbMatIn++;
        if (type.includes('Material') && type.includes('Non-Returnable')) metrics.nrtbMatIn++;
        if (type === 'Visitor') metrics.visitorsIn++;
        if (r.VehicleNo) metrics.vehiclesIn++;
      } else if (dir === 'OUT') {
        metrics.outTotal++;
        if (status === 'CONFIRMED' || status === 'APPROVED') metrics.outConfirmed++;
        if (type.includes('Material') && type.includes('Returnable')) metrics.rtbMatOut++;
        if (type.includes('Material') && type.includes('Non-Returnable')) metrics.nrtbMatOut++;
        if (type.includes('Equipment') && type.includes('Returnable')) metrics.rtbEquipOut++;
        if (type.includes('Equipment') && type.includes('Non-Returnable')) metrics.nrtbEquipOut++;
      }
      
      if (status === 'REJECTED') {
        metrics.rejectedTotal++;
      }
    });
    
    // Dynamic generation of Chart Data arrays for the last 7 distinct days
    const chartDataMap = {};
    const today = new Date();
    for (let d = 6; d >= 0; d--) {
      let day = new Date();
      day.setDate(today.getDate() - d);
      let dateStr = Utilities.formatDate(day, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      chartDataMap[dateStr] = { date: dateStr, inbound: 0, outbound: 0 };
    }
    
    records.forEach(r => {
      if (r.CreatedTime) {
        let rDate = r.CreatedTime.split(' ')[0];
        if (chartDataMap[rDate]) {
          if (r.Direction === 'IN') chartDataMap[rDate].inbound++;
          if (r.Direction === 'OUT') chartDataMap[rDate].outbound++;
        }
      }
    });
    
    return {
      success: true,
      registry: records,
      metrics: metrics,
      chartData: Object.values(chartDataMap)
    };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// ════════════════════════════════════════════════════════════════
// NEW PASS SUBMISSION CREATION (FIXED NAME)
// ════════════════════════════════════════════════════════════════
function createNewPass(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('GatePasses');
    
    const totalRows = sheet.getLastRow();
    const nextSerial = totalRows === 1 ? 10001 : parseInt(sheet.getRange(totalRows, 1).getValue().toString().split('-')[2]) + 1;
    const passNo = 'TM-' + payload.direction.toUpperCase() + '-' + nextSerial;
    
    let fileUrl = '';
    if (payload.fileBase64) {
      fileUrl = uploadBase64ToDrive(payload.fileBase64, passNo + '_verification.jpg');
    }
    
    const timestamp = new Date();
    
    let initialStatus = 'PENDING';
    let approvedByField = '';
    if (payload.role === 'Admin' || payload.role === 'Supervisor') {
      initialStatus = 'CONFIRMED';
      approvedByField = payload.username;
    }
    
    const rowValues = [
      passNo,
      timestamp,
      payload.direction,
      payload.gateNo,
      payload.passType,
      payload.visitorName,
      payload.contactNo,
      payload.vehicleNo,
      payload.identityNo,
      payload.company,
      payload.items,
      payload.companyTransfer,
      payload.storeIncharge,
      payload.invoiceDocNo,
      payload.grossWeight,
      payload.tareWeight,
      payload.netWeight,
      payload.transporterName,
      payload.consigneeAddress,
      initialStatus,
      fileUrl,
      payload.username,
      approvedByField
    ];
    
    sheet.appendRow(rowValues);
    return { success: true, passNo: passNo, status: initialStatus };
  } catch (err) {
    return { success: false, message: 'Submission execution failed: ' + err.toString() };
  }
}

// Helper: Base64 decoding
function uploadBase64ToDrive(base64Data, filename) {
  try {
    const splitData = base64Data.split(',');
    const contentType = splitData[0].split(';')[0].split(':')[1];
    const rawBytes = Utilities.base64Decode(splitData[1]);
    const blob = Utilities.newBlob(rawBytes, contentType, filename);
    
    let folder;
    if (ATTACHMENT_FOLDER_ID && ATTACHMENT_FOLDER_ID !== 'YOUR_DRIVE_FOLDER_ID_HERE') {
      folder = DriveApp.getFolderById(ATTACHMENT_FOLDER_ID);
    } else {
      folder = DriveApp.getRootFolder();
    }
    
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (e) {
    return 'Upload Failed: ' + e.toString();
  }
}

// ════════════════════════════════════════════════════════════════
// WORKFLOW LIFECYCLE (APPROVE / REJECT)
// ════════════════════════════════════════════════════════════════
function updateWorkflow(data) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('GatePasses');
    const rows = sheet.getDataRange().getValues();
    
    let targetRowIndex = -1;
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0].toString() === data.passNo) {
        targetRowIndex = i + 1;
        break;
      }
    }
    
    if (targetRowIndex === -1) return { success: false, message: 'Pass record not found.' };
    
    const finalStatus = data.type === 'approve' ? 'CONFIRMED' : 'REJECTED';
    
    sheet.getRange(targetRowIndex, 20).setValue(finalStatus);
    sheet.getRange(targetRowIndex, 23).setValue(data.username);
    
    return { success: true };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}

// ════════════════════════════════════════════════════════════════
// BULK ROW REMOVAL ENGINE (ADMIN PRIVILEGES ONLY)
// ════════════════════════════════════════════════════════════════
function deletePasses(passNumbers, userRole) {
  if (userRole !== 'Admin') {
    return { success: false, message: 'Security Exception: Administrative access clearance required.' };
  }
  
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('GatePasses');
    let lastRow = sheet.getLastRow();
    let countDeleted = 0;
    
    for (let i = lastRow; i >= 2; i--) {
      let currentPassNo = sheet.getRange(i, 1).getValue().toString();
      if (passNumbers.indexOf(currentPassNo) !== -1) {
        sheet.deleteRow(i);
        countDeleted++;
      }
    }
    
    return { success: true, message: countDeleted + ' records permanently deleted from ledger.' };
  } catch (err) {
    return { success: false, message: err.toString() };
  }
}
function addVisitorRowToDatabase(v) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("VISITORS");
    
    // Create tab dynamically if missing
    if (!sheet) {
      sheet = ss.insertSheet("VISITORS");
      sheet.appendRow([
        "PassNo", "VisitorName", "IdentityNo", "Company", "ContactNo", 
        "Address", "Purpose", "Meeting", "GateNo", "InTime", "OutTime", "PhotoUrl", "Status", "CreatedBy"
      ]);
      sheet.getRange(1, 1, 1, 14).setFontWeight("bold").setBackground("#f1f5f9");
    }
    
    // Map object definitions safely straight down spreadsheet cells rows
    sheet.appendRow([
      v.PassNo,
      v.VisitorName,
      v.IdentityNo,
      v.Company,
      v.ContactNo,
      v.Address,
      v.Purpose,
      v.Meeting,
      v.GateNo,
      v.InTime,
      v.OutTime,
      v.PhotoUrl,
      v.Status,
      v.CreatedBy
    ]);
    
    return { success: true, message: "Visitor matrix records processed." };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}
function updateVisitorExitInDatabase(passNo, outTime) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("VISITORS");
    if (!sheet) return { success: false, message: "VISITORS tab sheet not found" };

    var data = sheet.getDataRange().getValues();
    var passNoColumnIndex = 0; // Column A

    for (var i = 1; i < data.length; i++) {
      if (data[i][passNoColumnIndex].toString() === passNo.toString()) {
        // Column K is Out Time (11th column -> Index 11)
        sheet.getRange(i + 1, 11).setValue(outTime);
        // Column M is Status (13th column -> Index 13)
        sheet.getRange(i + 1, 13).setValue("OUT");
        
        return { success: true, message: "Spreadsheet records marked OUT." };
      }
    }
    return { success: false, message: "Pass ID match not found in sheet rows." };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}
function recordVisitorExit(payload) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("VISITORS");
    if (!sheet) {
      return { success: false, message: "VISITORS ledger sheet not found." };
    }

    var data = sheet.getDataRange().getValues();
    var foundRowIndex = -1;
    var inTimeValue = "";

    // Search structural indices row matching tracking PassNo (Column A)
    for (var i = 1; i < data.length; i++) {
      if (data[i][0].toString().trim() === payload.passNo.toString().trim()) {
        foundRowIndex = i + 1; // Translate loop array coordinate into spreadsheet grid row index
        inTimeValue = data[i][9]; // Extract InTime value from Column J (index 9)
        break;
      }
    }

    if (foundRowIndex === -1) {
      return { success: false, message: "No matching visitor entry found for " + payload.passNo };
    }

    // Process duration metrics mathematically 
    var durationText = "—";
    if (inTimeValue) {
      try {
        var diffMs = new Date(payload.outTime) - new Date(inTimeValue);
        if (diffMs > 0) {
          var totalMin = Math.floor(diffMs / 60000);
          var hrs = Math.floor(totalMin / 60);
          var mins = totalMin % 60;
          durationText = hrs + "h " + mins + "m";
        }
      } catch (e) {
        durationText = "Calculated Live";
      }
    }

    // Write structural status tracking fields directly into spreadsheet cell coordinates
    // Column K (11) = OutTime Timestamp
    sheet.getRange(foundRowIndex, 11).setValue(payload.outTime);
    // Column M (13) = Operational Status 
    sheet.getRange(foundRowIndex, 13).setValue("OUT");
    
    return { 
      success: true, 
      duration: durationText,
      message: "Visitor checkout updated successfully." 
    };

  } catch (error) {
    return { success: false, message: error.toString() };
  }
}
function fetchVisitorRegistry() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("VISITORS");
    
    if (!sheet) {
      return { success: true, visitors: [] }; // Return empty array if sheet tab doesn't exist yet
    }

    var data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, visitors: [] }; // Only headers found
    }

    var visitorsArray = [];

    // Loop through sheet data starting from Row 2 to parse stored records
    for (var i = 1; i < data.length; i++) {
      visitorsArray.push({
        PassNo: data[i][0] ? data[i][0].toString() : "",
        VisitorName: data[i][1] ? data[i][1].toString() : "",
        IdentityNo: data[i][2] ? data[i][2].toString() : "",
        Company: data[i][3] ? data[i][3].toString() : "",
        ContactNo: data[i][4] ? data[i][4].toString() : "",
        Address: data[i][5] ? data[i][5].toString() : "",
        Purpose: data[i][6] ? data[i][6].toString() : "",
        Meeting: data[i][7] ? data[i][7].toString() : "",
        GateNo: data[i][8] ? data[i][8].toString() : "",
        InTime: data[i][9] ? data[i][9].toString() : "",
        OutTime: data[i][10] ? data[i][10].toString() : "",
        PhotoUrl: data[i][11] ? data[i][11].toString() : "",
        Status: data[i][12] ? data[i][12].toString() : "IN",
        CreatedBy: data[i][13] ? data[i][13].toString() : ""
      });
    }

    // Sort entries so the newest arrivals appear at the top of your layout
    visitorsArray.reverse();

    return { success: true, visitors: visitorsArray };

  } catch (error) {
    return { success: false, message: error.toString(), visitors: [] };
  }
}
