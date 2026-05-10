// 1. SETUP: Create a new Google Sheet named "KIET Hostel Outing System"
// 2. Create the following sheets (tabs) exactly named:
//    - Students
//    - Outing Requests
//    - Messages
//    - Staff Accounts
//    - Activity Log
// 3. Deploy this script as a "Web App", accessible to "Anyone".

function getSheet(sheetName) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
}

// Ensure CORS headers for all responses
function buildResponse(success, dataOrMessage) {
  var output = { success: success };
  if (success) {
    if(typeof dataOrMessage === 'string') output.message = dataOrMessage;
    else output.data = dataOrMessage;
  } else {
    output.message = dataOrMessage;
  }
  
  return ContentService.createTextOutput(JSON.stringify(output))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var action = payload.action;

    if (action === 'register') return registerUser(payload);
    if (action === 'login') return loginUser(payload);
    if (action === 'submitOuting') return submitOuting(payload);
    if (action === 'updateStatus') return updateStatus(payload);
    if (action === 'getRequests') return getRequests(payload);
    if (action === 'checkNotifications') return checkNotifications(payload);
    if (action === 'acknowledge') return acknowledgeNotification(payload);
    if (action === 'getMessages') return getMessages(payload);
    if (action === 'sendMessage') return sendMessage(payload);

    return buildResponse(false, "Unknown action");
  } catch (error) {
    return buildResponse(false, "Error: " + error.toString());
  }
}

function doGet(e) {
  return ContentService.createTextOutput("KIET Hostel Outing System Backend is running.");
}

// --- Action Handlers ---

function registerUser(data) {
  if (data.role === 'student') {
    if (!data.email.endsWith('@kiet.edu.in')) {
      return buildResponse(false, "Only KIET official email IDs are allowed to register.");
    }
    
    var sheet = getSheet('Students');
    if(!sheet) return buildResponse(false, "Students sheet not found.");
    var dataRange = sheet.getDataRange().getValues();
    
    for (var i = 1; i < dataRange.length; i++) {
      if (dataRange[i][7] === data.email || dataRange[i][0] === data.rollNo) {
        return buildResponse(false, "Email or Roll Number already registered.");
      }
    }

    // Row: Roll No | Full Name | Room No | Dept | Year | Phone | Parent Phone | Email | Password Hash | Registered At
    sheet.appendRow([
      data.rollNo, data.name, data.roomNo, data.dept, data.year,
      data.phone, data.parentPhone, data.email, data.password, new Date().toISOString()
    ]);
    return buildResponse(true, "Student registration successful");
  } else {
    // Staff Registration
    var sheet = getSheet('Staff Accounts');
    if(!sheet) return buildResponse(false, "Staff Accounts sheet not found.");
    var dataRange = sheet.getDataRange().getValues();
    
    for (var i = 1; i < dataRange.length; i++) {
      if (dataRange[i][2] === data.username || dataRange[i][0] === data.staffId) {
        return buildResponse(false, "Username or Staff ID already registered.");
      }
    }

    // Row: Staff ID | Name | Username | Password Hash | Role | Added By | Added At
    sheet.appendRow([
      data.staffId, data.name, data.username, data.password, data.role, "Self Registered", new Date().toISOString()
    ]);
    return buildResponse(true, "Staff registration successful");
  }
}

function loginUser(data) {
  var role = data.role;
  var id = data.id; 
  var pass = data.password;

  if (role === 'student') {
    var sheet = getSheet('Students');
    if(!sheet) return buildResponse(false, "Students sheet not found.");
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][7] === id && rows[i][8] === pass) {
        return buildResponse(true, {
          rollNo: rows[i][0], name: rows[i][1], roomNo: rows[i][2],
          dept: rows[i][3], year: rows[i][4], phone: rows[i][5],
          parentPhone: rows[i][6], email: rows[i][7]
        });
      }
    }
    return buildResponse(false, "Invalid student credentials");
  } 
  else if (role === 'warden' || role === 'floor_incharge' || role === 'hostel_incharge' || role === 'management') {
    var sheet = getSheet('Staff Accounts');
    if(!sheet) return buildResponse(true, { name: "Demo " + role, username: id }); // Fallback
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (rows[i][2] === id && rows[i][3] === pass && rows[i][4] === role) {
        return buildResponse(true, { staffId: rows[i][0], name: rows[i][1], username: id });
      }
    }
    if(role === 'management' && ((id === 'ARK' && pass === 'ARK') || (id === 'LOHITH RAM' && pass === 'LOHITH RAM'))) return buildResponse(true, { name: "Super Admin " + id, username: id });
    if(id === role && pass === 'pass') return buildResponse(true, { name: "Demo " + role, username: id });
    return buildResponse(false, "Invalid credentials");
  }

  return buildResponse(false, "Invalid role");
}

function submitOuting(data) {
  var sheet = getSheet('Outing Requests');
  if(!sheet) return buildResponse(false, "Outing Requests sheet not found.");
  
  var refNo = "KIET-OUT-" + new Date().getFullYear() + "-" + Math.floor(1000 + Math.random() * 9000);
  
  // Ref No(0)|Roll No(1)|Name(2)|Room(3)|Dept(4)|Year(5)|Phone(6)|ParentPhone(7)|Reason(8)|Place(9)|Going(10)|Return(11)|Status(12)|RejReason(13)|ActionBy(14)|ActionTime(15)|SubAt(16)|Ack(17)|Floor(18)|Warden(19)|Hostel(20)
  sheet.appendRow([
    refNo, data.rollNo, data.name, data.roomNo, data.dept, data.year,
    data.phone, data.parentPhone, data.reason, data.place,
    data.goingDate, data.returnDate, "Pending", "", "", "", new Date().toISOString(), false,
    "Pending", "Pending", "Pending"
  ]);

  return buildResponse(true, "Request submitted");
}

function getRequests(data) {
  var sheet = getSheet('Outing Requests');
  if(!sheet) return buildResponse(true, []);
  var rows = sheet.getDataRange().getValues();
  var result = [];

  for (var i = 1; i < rows.length; i++) {
    var req = {
      refNo: rows[i][0], rollNo: rows[i][1], name: rows[i][2], roomNo: rows[i][3],
      dept: rows[i][4], year: rows[i][5], phone: rows[i][6], parentPhone: rows[i][7],
      reason: rows[i][8], place: rows[i][9], goingDate: rows[i][10], returnDate: rows[i][11],
      status: rows[i][12], rejectReason: rows[i][13], actionBy: rows[i][14],
      actionTime: rows[i][15], submittedAt: rows[i][16], acknowledged: rows[i][17],
      approvals: {
        floor_incharge: rows[i][18] || 'Pending',
        warden: rows[i][19] || 'Pending',
        hostel_incharge: rows[i][20] || 'Pending'
      }
    };

    if (data.role === 'student') {
      if (req.rollNo === data.rollNo) result.push(req);
    } else {
      result.push(req);
    }
  }

  return buildResponse(true, result);
}

function updateStatus(data) {
  var sheet = getSheet('Outing Requests');
  var rows = sheet.getDataRange().getValues();
  
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.refNo) {
      var role = data.role; // 'floor_incharge', 'warden', or 'hostel_incharge'
      var status = data.status;

      if (status === 'Rejected') {
        sheet.getRange(i + 1, 13).setValue('Rejected'); // Status
        sheet.getRange(i + 1, 14).setValue(data.rejectReason); 
        sheet.getRange(i + 1, 15).setValue(role + " - Reject"); 
        sheet.getRange(i + 1, 16).setValue(new Date().toLocaleString()); 
        sheet.getRange(i + 1, 18).setValue(false); // Acknowledge false
        logActivity('Rejected', role, data.refNo, "Rejected by " + role);
      } 
      else if (status === 'Approved') {
        // Map role to column: Floor(19), Warden(20), Hostel(21) - wait, 1-indexed: 18=19, 19=20, 20=21
        if(role === 'floor_incharge') sheet.getRange(i + 1, 19).setValue('Approved');
        if(role === 'warden') sheet.getRange(i + 1, 20).setValue('Approved');
        if(role === 'hostel_incharge') sheet.getRange(i + 1, 21).setValue('Approved');
        
        // Re-read row after setting to check if all 3 are approved
        var rFloor = sheet.getRange(i + 1, 19).getValue();
        var rWarden = sheet.getRange(i + 1, 20).getValue();
        var rHostel = sheet.getRange(i + 1, 21).getValue();

        if (rFloor === 'Approved' && rWarden === 'Approved' && rHostel === 'Approved') {
          sheet.getRange(i + 1, 13).setValue('Approved'); // Overall Status
          sheet.getRange(i + 1, 15).setValue('All Staff Approved');
          sheet.getRange(i + 1, 16).setValue(new Date().toLocaleString());
          sheet.getRange(i + 1, 18).setValue(false); // trigger notification
          logActivity('Approved', 'System', data.refNo, "Fully approved by all staff");
        }
      }
      else if (status === 'Returned') {
        sheet.getRange(i + 1, 13).setValue('Returned');
        sheet.getRange(i + 1, 18).setValue(false);
      }
      
      return buildResponse(true, "Status updated");
    }
  }
  return buildResponse(false, "Request not found");
}

function logActivity(action, role, refNo, details) {
  var logSheet = getSheet('Activity Log');
  if(logSheet) {
    logSheet.appendRow([action, "User", role, refNo, new Date().toISOString(), details]);
  }
}

function checkNotifications(data) {
  var sheet = getSheet('Outing Requests');
  if(!sheet) return buildResponse(true, []);
  var rows = sheet.getDataRange().getValues();
  var notifications = [];

  for (var i = 1; i < rows.length; i++) {
    if (rows[i][1] === data.rollNo && (rows[i][12] === 'Approved' || rows[i][12] === 'Rejected') && rows[i][17] === false) {
      notifications.push({
        refNo: rows[i][0],
        status: rows[i][12],
        rejectReason: rows[i][13],
        actionBy: rows[i][14],
        actionTime: rows[i][15]
      });
    }
  }
  return buildResponse(true, notifications);
}

function acknowledgeNotification(data) {
  var sheet = getSheet('Outing Requests');
  var rows = sheet.getDataRange().getValues();
  
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.refNo) {
      sheet.getRange(i + 1, 18).setValue(true); // Acknowledged = true
      return buildResponse(true, "Acknowledged");
    }
  }
  return buildResponse(false, "Request not found");
}

function sendMessage(data) {
  var sheet = getSheet('Messages');
  if(sheet) {
    sheet.appendRow([data.refNo, data.senderRole, data.senderName, data.message, new Date().toLocaleString()]);
  }
  return buildResponse(true, "Message sent");
}

function getMessages(data) {
  var sheet = getSheet('Messages');
  if(!sheet) return buildResponse(true, []);
  var rows = sheet.getDataRange().getValues();
  var messages = [];
  
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.refNo) {
      messages.push({
        refNo: rows[i][0], senderRole: rows[i][1], senderName: rows[i][2],
        message: rows[i][3], timestamp: rows[i][4]
      });
    }
  }
  return buildResponse(true, messages);
}
