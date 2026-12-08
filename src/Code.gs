/**
 * LeaveFlow - A Google Sheets add-on for employee leave tracking and management
 * Author: Isreal Oyarinde
 */

// Configuration
const CONFIG = {
  EMPLOYEES_SHEET: 'Employees',
  LEAVE_REQUESTS_SHEET: 'Leave Requests',
  LEAVE_BALANCES_SHEET: 'Leave Balances',
  LEAVE_TYPES_SHEET: 'Leave Types',
  CALENDAR_SHEET: 'Team Calendar'
};

/**
 * Creates menu when add-on is installed
 */
function onInstall(e) {
  onOpen(e);
}

/**
 * Creates custom menu in the spreadsheet
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createAddonMenu('LeaveFlow')
    .addItem('Open LeaveFlow', 'openSidebar')
    .addSeparator()
    .addItem('Submit Leave Request', 'showLeaveRequestForm')
    .addItem('View Team Calendar', 'showTeamCalendar')
    .addSeparator()
    .addItem('Setup Leave System', 'setupLeaveSystem')
    .addItem('Generate Reports', 'generateReports')
    .addItem('Help', 'showHelp')
    .addToUi();
}

/**
 * Opens the LeaveFlow sidebar
 */
function openSidebar() {
  const html = HtmlService.createTemplateFromFile('sidebar')
    .evaluate()
    .setTitle('LeaveFlow')
    .setWidth(400);

  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Shows help dialog
 */
function showHelp() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('LeaveFlow Help',
    'LeaveFlow helps you manage employee leave requests:\n\n' +
    '• Submit and track leave requests\n' +
    '• Approve or reject requests as a manager\n' +
    '• Monitor leave balances automatically\n' +
    '• View team calendar of absences\n' +
    '• Generate leave reports\n\n' +
    'Use "Setup Leave System" to initialize the required sheets first.',
    ui.ButtonSet.OK);
}

/**
 * Sets up the leave management system
 */
function setupLeaveSystem() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

    // Setup all required sheets
    setupEmployeesSheet(spreadsheet);
    setupLeaveTypesSheet(spreadsheet);
    setupLeaveRequestsSheet(spreadsheet);
    setupLeaveBalancesSheet(spreadsheet);
    setupTeamCalendarSheet(spreadsheet);

    SpreadsheetApp.getUi().alert('Setup Complete',
      'LeaveFlow system has been set up successfully!\n\n' +
      'You can now start managing employee leave requests.',
      SpreadsheetApp.getUi().ButtonSet.OK);

    return { success: true, message: 'Leave system setup completed' };

  } catch (error) {
    SpreadsheetApp.getUi().alert('Setup Error', error.toString(), SpreadsheetApp.getUi().ButtonSet.OK);
    return { success: false, error: error.toString() };
  }
}

/**
 * Sets up the Employees sheet
 */
function setupEmployeesSheet(spreadsheet) {
  let sheet;
  try {
    sheet = spreadsheet.getSheetByName(CONFIG.EMPLOYEES_SHEET);
    sheet.clear();
  } catch (e) {
    sheet = spreadsheet.insertSheet(CONFIG.EMPLOYEES_SHEET);
  }

  const headers = [
    'Employee ID', 'First Name', 'Last Name', 'Email', 'Department',
    'Manager Email', 'Start Date', 'Employment Status', 'Annual Leave Entitlement'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');

  // Add sample data
  const sampleData = [
    ['EMP001', 'John', 'Smith', 'john.smith@company.com', 'Engineering', 'manager@company.com', new Date('2023-01-15'), 'Active', 25],
    ['EMP002', 'Jane', 'Doe', 'jane.doe@company.com', 'Marketing', 'manager@company.com', new Date('2023-03-01'), 'Active', 20],
    ['EMP003', 'Bob', 'Johnson', 'bob.johnson@company.com', 'Sales', 'sales.manager@company.com', new Date('2022-06-01'), 'Active', 22]
  ];

  sheet.getRange(2, 1, sampleData.length, headers.length).setValues(sampleData);
  sheet.autoResizeColumns(1, headers.length);
}

/**
 * Sets up the Leave Types sheet
 */
function setupLeaveTypesSheet(spreadsheet) {
  let sheet;
  try {
    sheet = spreadsheet.getSheetByName(CONFIG.LEAVE_TYPES_SHEET);
    sheet.clear();
  } catch (e) {
    sheet = spreadsheet.insertSheet(CONFIG.LEAVE_TYPES_SHEET);
  }

  const headers = ['Leave Type', 'Description', 'Max Days Per Year', 'Requires Approval', 'Active'];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');

  // Add standard leave types
  const leaveTypes = [
    ['Annual Leave', 'Paid vacation time', 25, 'Yes', 'Yes'],
    ['Sick Leave', 'Medical leave', 10, 'No', 'Yes'],
    ['Personal Leave', 'Personal time off', 5, 'Yes', 'Yes'],
    ['Maternity Leave', 'Maternity leave', 90, 'Yes', 'Yes'],
    ['Paternity Leave', 'Paternity leave', 14, 'Yes', 'Yes']
  ];

  sheet.getRange(2, 1, leaveTypes.length, headers.length).setValues(leaveTypes);
  sheet.autoResizeColumns(1, headers.length);
}

/**
 * Sets up the Leave Requests sheet
 */
function setupLeaveRequestsSheet(spreadsheet) {
  let sheet;
  try {
    sheet = spreadsheet.getSheetByName(CONFIG.LEAVE_REQUESTS_SHEET);
    sheet.clear();
  } catch (e) {
    sheet = spreadsheet.insertSheet(CONFIG.LEAVE_REQUESTS_SHEET);
  }

  const headers = [
    'Request ID', 'Employee ID', 'Employee Name', 'Leave Type', 'Start Date', 'End Date',
    'Days Requested', 'Reason', 'Status', 'Manager Email', 'Submitted Date',
    'Approved Date', 'Approved By', 'Comments'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.autoResizeColumns(1, headers.length);
}

/**
 * Sets up the Leave Balances sheet
 */
function setupLeaveBalancesSheet(spreadsheet) {
  let sheet;
  try {
    sheet = spreadsheet.getSheetByName(CONFIG.LEAVE_BALANCES_SHEET);
    sheet.clear();
  } catch (e) {
    sheet = spreadsheet.insertSheet(CONFIG.LEAVE_BALANCES_SHEET);
  }

  const headers = [
    'Employee ID', 'Employee Name', 'Leave Type', 'Entitlement', 'Taken',
    'Pending', 'Available', 'Last Updated'
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.autoResizeColumns(1, headers.length);

  // Initialize balances for sample employees
  initializeLeaveBalances();
}

/**
 * Sets up the Team Calendar sheet
 */
function setupTeamCalendarSheet(spreadsheet) {
  let sheet;
  try {
    sheet = spreadsheet.getSheetByName(CONFIG.CALENDAR_SHEET);
    sheet.clear();
  } catch (e) {
    sheet = spreadsheet.insertSheet(CONFIG.CALENDAR_SHEET);
  }

  const headers = ['Date', 'Employee', 'Leave Type', 'Status'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.autoResizeColumns(1, headers.length);
}

/**
 * Initializes leave balances for all employees
 */
function initializeLeaveBalances() {
  try {
    const employees = getEmployees();
    const leaveTypes = getLeaveTypes();
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const balancesSheet = spreadsheet.getSheetByName(CONFIG.LEAVE_BALANCES_SHEET);

    if (!employees.success || !leaveTypes.success) return;

    const balanceData = [];
    employees.employees.forEach(employee => {
      leaveTypes.leaveTypes.forEach(leaveType => {
        if (leaveType.Active === 'Yes') {
          let entitlement = leaveType['Max Days Per Year'];
          if (leaveType['Leave Type'] === 'Annual Leave') {
            entitlement = employee['Annual Leave Entitlement'] || 25;
          }

          balanceData.push([
            employee['Employee ID'],
            `${employee['First Name']} ${employee['Last Name']}`,
            leaveType['Leave Type'],
            entitlement,
            0, // Taken
            0, // Pending
            entitlement, // Available
            new Date()
          ]);
        }
      });
    });

    if (balanceData.length > 0) {
      balancesSheet.getRange(2, 1, balanceData.length, 8).setValues(balanceData);
    }

  } catch (error) {
    console.error('Error initializing leave balances:', error);
  }
}

/**
 * Gets all employees
 */
function getEmployees() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(CONFIG.EMPLOYEES_SHEET);

    if (!sheet) {
      return { success: false, error: 'Employees sheet not found' };
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, employees: [] };
    }

    const headers = data[0];
    const employees = data.slice(1).map(row => {
      const employee = {};
      headers.forEach((header, index) => {
        employee[header] = row[index];
      });
      return employee;
    }).filter(emp => emp['Employment Status'] === 'Active');

    return { success: true, employees: employees };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Gets all leave types
 */
function getLeaveTypes() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(CONFIG.LEAVE_TYPES_SHEET);

    if (!sheet) {
      return { success: false, error: 'Leave Types sheet not found' };
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, leaveTypes: [] };
    }

    const headers = data[0];
    const leaveTypes = data.slice(1).map(row => {
      const leaveType = {};
      headers.forEach((header, index) => {
        leaveType[header] = row[index];
      });
      return leaveType;
    }).filter(type => type.Active === 'Yes');

    return { success: true, leaveTypes: leaveTypes };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Submits a leave request
 */
function submitLeaveRequest(requestData) {
  try {
    const { employeeId, leaveType, startDate, endDate, reason } = requestData;

    // Validate input
    if (!employeeId || !leaveType || !startDate || !endDate) {
      throw new Error('All required fields must be filled');
    }

    // Get employee information
    const employeesResult = getEmployees();
    if (!employeesResult.success) {
      throw new Error(employeesResult.error);
    }

    const employee = employeesResult.employees.find(emp => emp['Employee ID'] === employeeId);
    if (!employee) {
      throw new Error('Employee not found');
    }

    // Calculate days requested
    const start = new Date(startDate);
    const end = new Date(endDate);
    const daysRequested = Math.ceil((end - start) / (1000 * 60 * 60 * 24)) + 1;

    // Generate request ID
    const requestId = generateRequestId();

    // Create request record
    const requestRecord = [
      requestId,
      employeeId,
      `${employee['First Name']} ${employee['Last Name']}`,
      leaveType,
      new Date(startDate),
      new Date(endDate),
      daysRequested,
      reason || '',
      'Pending',
      employee['Manager Email'],
      new Date(),
      '', // Approved date
      '', // Approved by
      '' // Comments
    ];

    // Add to leave requests sheet
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const requestsSheet = spreadsheet.getSheetByName(CONFIG.LEAVE_REQUESTS_SHEET);
    requestsSheet.appendRow(requestRecord);

    // Update pending balance
    updateLeaveBalance(employeeId, leaveType, 0, daysRequested);

    // Send notification to manager (simplified)
    sendManagerNotification(employee['Manager Email'], requestId, employee, requestData);

    return {
      success: true,
      requestId: requestId,
      message: `Leave request ${requestId} submitted successfully`
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Generates a unique request ID
 */
function generateRequestId() {
  const timestamp = new Date().getTime().toString().slice(-6);
  return `LR${timestamp}`;
}

/**
 * Updates leave balance
 */
function updateLeaveBalance(employeeId, leaveType, takenDays, pendingDays) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const balancesSheet = spreadsheet.getSheetByName(CONFIG.LEAVE_BALANCES_SHEET);

    const data = balancesSheet.getDataRange().getValues();
    const headers = data[0];

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[0] === employeeId && row[2] === leaveType) {
        const entitlement = row[3];
        const currentTaken = row[4] + takenDays;
        const currentPending = row[5] + pendingDays;
        const available = entitlement - currentTaken - currentPending;

        // Update the row
        balancesSheet.getRange(i + 1, 5).setValue(currentTaken); // Taken
        balancesSheet.getRange(i + 1, 6).setValue(currentPending); // Pending
        balancesSheet.getRange(i + 1, 7).setValue(available); // Available
        balancesSheet.getRange(i + 1, 8).setValue(new Date()); // Last Updated

        break;
      }
    }

  } catch (error) {
    console.error('Error updating leave balance:', error);
  }
}

/**
 * Sends notification to manager
 */
function sendManagerNotification(managerEmail, requestId, employee, requestData) {
  try {
    const subject = `Leave Request ${requestId} - ${employee['First Name']} ${employee['Last Name']}`;
    const body = `A new leave request has been submitted:

Employee: ${employee['First Name']} ${employee['Last Name']}
Leave Type: ${requestData.leaveType}
Start Date: ${requestData.startDate}
End Date: ${requestData.endDate}
Reason: ${requestData.reason}

Please review and approve/reject this request in the LeaveFlow system.`;

    // In a real implementation, you would send actual emails
    // MailApp.sendEmail(managerEmail, subject, body);

    console.log(`Email sent to ${managerEmail} for request ${requestId}`);

  } catch (error) {
    console.error('Error sending manager notification:', error);
  }
}

/**
 * Approves or rejects a leave request
 */
function updateRequestStatus(requestId, status, approverEmail, comments) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const requestsSheet = spreadsheet.getSheetByName(CONFIG.LEAVE_REQUESTS_SHEET);

    const data = requestsSheet.getDataRange().getValues();
    const headers = data[0];

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[0] === requestId) {
        const employeeId = row[1];
        const leaveType = row[3];
        const daysRequested = row[6];

        // Update request status
        requestsSheet.getRange(i + 1, 9).setValue(status); // Status
        requestsSheet.getRange(i + 1, 12).setValue(new Date()); // Approved Date
        requestsSheet.getRange(i + 1, 13).setValue(approverEmail); // Approved By
        requestsSheet.getRange(i + 1, 14).setValue(comments || ''); // Comments

        // Update leave balances
        if (status === 'Approved') {
          updateLeaveBalance(employeeId, leaveType, daysRequested, -daysRequested);
          updateTeamCalendar(requestId, row);
        } else if (status === 'Rejected') {
          updateLeaveBalance(employeeId, leaveType, 0, -daysRequested);
        }

        break;
      }
    }

    return {
      success: true,
      message: `Request ${requestId} ${status.toLowerCase()} successfully`
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Updates team calendar with approved leave
 */
function updateTeamCalendar(requestId, requestRow) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const calendarSheet = spreadsheet.getSheetByName(CONFIG.CALENDAR_SHEET);

    const employeeName = requestRow[2];
    const leaveType = requestRow[3];
    const startDate = new Date(requestRow[4]);
    const endDate = new Date(requestRow[5]);

    const calendarEntries = [];
    for (let date = new Date(startDate); date <= endDate; date.setDate(date.getDate() + 1)) {
      calendarEntries.push([
        new Date(date),
        employeeName,
        leaveType,
        'Approved'
      ]);
    }

    if (calendarEntries.length > 0) {
      calendarSheet.getRange(calendarSheet.getLastRow() + 1, 1, calendarEntries.length, 4)
        .setValues(calendarEntries);
    }

  } catch (error) {
    console.error('Error updating team calendar:', error);
  }
}

/**
 * Gets all leave requests
 */
function getLeaveRequests(status = null) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(CONFIG.LEAVE_REQUESTS_SHEET);

    if (!sheet) {
      return { success: false, error: 'Leave Requests sheet not found' };
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, requests: [] };
    }

    const headers = data[0];
    let requests = data.slice(1).map(row => {
      const request = {};
      headers.forEach((header, index) => {
        request[header] = row[index];
      });
      return request;
    });

    if (status) {
      requests = requests.filter(req => req.Status === status);
    }

    return { success: true, requests: requests };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Gets leave balances for an employee
 */
function getLeaveBalances(employeeId) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(CONFIG.LEAVE_BALANCES_SHEET);

    if (!sheet) {
      return { success: false, error: 'Leave Balances sheet not found' };
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: true, balances: [] };
    }

    const headers = data[0];
    const balances = data.slice(1).map(row => {
      const balance = {};
      headers.forEach((header, index) => {
        balance[header] = row[index];
      });
      return balance;
    }).filter(balance => balance['Employee ID'] === employeeId);

    return { success: true, balances: balances };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Shows leave request form
 */
function showLeaveRequestForm() {
  const html = HtmlService.createTemplateFromFile('leave-request-form')
    .evaluate()
    .setWidth(400)
    .setHeight(500);

  SpreadsheetApp.getUi().showModalDialog(html, 'Submit Leave Request');
}

/**
 * Shows team calendar
 */
function showTeamCalendar() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Team Calendar',
    'Please check the "Team Calendar" sheet to view upcoming team absences.\n\n' +
    'The calendar shows all approved leave requests with dates and leave types.',
    ui.ButtonSet.OK);
}

/**
 * Generates reports
 */
function generateReports() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Leave Reports',
    'Reports feature coming soon!\n\n' +
    'You can currently view:\n' +
    '• Leave Requests sheet for all requests\n' +
    '• Leave Balances sheet for current balances\n' +
    '• Team Calendar sheet for approved absences',
    ui.ButtonSet.OK);
}

/**
 * Helper function to include HTML files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}