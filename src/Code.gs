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
  CALENDAR_SHEET: 'Team Calendar',
  HOLIDAYS_SHEET: 'Holidays',
  APPROVERS_PROP: 'leaveflow.approvers',
  WORKING_WEEK_PROP: 'leaveflow.workingWeek',
  ACCRUAL_PROP: 'leaveflow.accrual'
};

// Weekday names indexed the way JavaScript reports them (Sunday = 0 ... Saturday = 6),
// so a Sunday-Thursday or Saturday-Wednesday working week is expressed exactly
// like a Monday-Friday one. No country's calendar is assumed anywhere.
const WEEKDAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

// Working week used until the user configures their own.
const DEFAULT_WORKING_WEEK = [1, 2, 3, 4, 5];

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
    .createAddonMenu()
    .addItem('Open LeaveFlow', 'openSidebar')
    .addSeparator()
    .addItem('Submit Leave Request', 'showLeaveRequestForm')
    .addItem('View Team Calendar', 'showTeamCalendar')
    .addSeparator()
    .addItem('Setup Leave System', 'setupLeaveSystem')
    .addItem('Leave Settings', 'showLeaveSettings')
    .addItem('Apply Accrual and Carry-Over', 'applyAccrualAndCarryOverFromMenu')
    .addItem('Manage Approvers', 'manageApprovers')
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
    'Use "Setup Leave System" to initialize the required sheets first.\n\n' +
    'Use "Leave Settings" to choose your working week (any set of weekdays), ' +
    'to build your own public-holiday list — it starts empty, LeaveFlow ships ' +
    'no national calendar — and to define an accrual rule.',
    ui.ButtonSet.OK);
}

/**
 * Sets up the leave management system
 */
function setupLeaveSystem() {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

    const confirmation = confirmDestructiveSetup_(spreadsheet, [
      CONFIG.EMPLOYEES_SHEET, CONFIG.LEAVE_TYPES_SHEET, CONFIG.LEAVE_REQUESTS_SHEET,
      CONFIG.LEAVE_BALANCES_SHEET, CONFIG.CALENDAR_SHEET, CONFIG.HOLIDAYS_SHEET
    ]);
    if (!confirmation.proceed) {
      return { success: false, cancelled: true, error: confirmation.message, message: confirmation.message };
    }

    // Setup all required sheets
    setupEmployeesSheet(spreadsheet);
    setupLeaveTypesSheet(spreadsheet);
    setupLeaveRequestsSheet(spreadsheet);
    setupLeaveBalancesSheet(spreadsheet);
    setupTeamCalendarSheet(spreadsheet);
    setupHolidaysSheet(spreadsheet);

    SpreadsheetApp.getUi().alert('Setup Complete',
      'LeaveFlow system has been set up successfully!\n\n' +
      'You can now start managing employee leave requests.\n\n' +
      'The Holidays sheet was created empty on purpose — add the public ' +
      'holidays your organisation observes under LeaveFlow > Leave Settings, ' +
      'along with the weekdays your team works.',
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
 * Sets up the Holidays sheet.
 * The list is created empty and stays empty until the user fills it in:
 * public holidays differ by country, state and employer, so LeaveFlow ships
 * no national calendar of its own.
 */
function setupHolidaysSheet(spreadsheet) {
  let sheet;
  try {
    sheet = spreadsheet.getSheetByName(CONFIG.HOLIDAYS_SHEET);
    sheet.clear();
  } catch (e) {
    sheet = spreadsheet.insertSheet(CONFIG.HOLIDAYS_SHEET);
  }

  const headers = ['Date', 'Holiday Name', 'Repeats Every Year'];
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
 * Returns the configured working week.
 * Days are JavaScript weekday numbers (Sunday = 0 ... Saturday = 6). An
 * unconfigured document falls back to Monday-Friday and reports that it is a
 * fallback rather than a choice the user made.
 */
function getWorkingWeek() {
  let days = [];

  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(CONFIG.WORKING_WEEK_PROP) || '';
    days = normaliseWeekdayList_(raw.split(','));
  } catch (e) {
    days = [];
  }

  const configured = days.length > 0;
  if (!configured) days = DEFAULT_WORKING_WEEK.slice();

  return {
    success: true,
    configured: configured,
    days: days,
    dayNames: days.map(function(day) { return WEEKDAY_NAMES[day]; }),
    label: days.map(function(day) { return WEEKDAY_NAMES[day].substring(0, 3); }).join(', ')
  };
}

/**
 * Turns a loose list of weekday values into a sorted, de-duplicated list of 0-6
 */
function normaliseWeekdayList_(values) {
  const out = [];

  (values || []).forEach(function(value) {
    const day = parseInt(String(value).trim(), 10);
    if (!isNaN(day) && day >= 0 && day <= 6 && out.indexOf(day) === -1) out.push(day);
  });

  return out.sort(function(a, b) { return a - b; });
}

/**
 * Stores the working week. At least one weekday is required.
 */
function setWorkingWeek(days) {
  try {
    const cleaned = normaliseWeekdayList_(Array.isArray(days) ? days : String(days || '').split(','));
    if (cleaned.length === 0) {
      return { success: false, error: 'Select at least one working day.' };
    }

    PropertiesService.getDocumentProperties()
      .setProperty(CONFIG.WORKING_WEEK_PROP, cleaned.join(','));

    const names = cleaned.map(function(day) { return WEEKDAY_NAMES[day]; });
    return {
      success: true,
      days: cleaned,
      message: 'Working week saved: ' + names.join(', ') + '. Leave day counts now use these weekdays.'
    };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Reads the public-holiday list in one batched read.
 * Never throws: a document without the sheet reports an empty, unconfigured
 * list so the sidebar and settings dialog still open.
 */
function getHolidays() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.HOLIDAYS_SHEET);
    if (!sheet) {
      return {
        success: true, configured: false, holidays: [],
        message: 'Holidays sheet not found. Run "Setup Leave System" to create it.'
      };
    }

    const data = sheet.getDataRange().getValues();
    const holidays = [];

    for (let i = 1; i < data.length; i++) {
      const date = toDateOrNull_(data[i][0]);
      if (!date) continue;
      const key = formatDateKey_(date);
      holidays.push({
        date: key,
        monthDay: key.substring(5),
        name: String(data[i][1] || '').trim(),
        repeatsAnnually: isYes_(data[i][2])
      });
    }

    holidays.sort(function(a, b) { return a.date < b.date ? -1 : (a.date > b.date ? 1 : 0); });

    return {
      success: true, configured: true, holidays: holidays,
      message: holidays.length === 0 ? 'No public holidays have been added yet.' : ''
    };

  } catch (error) {
    return { success: false, configured: false, holidays: [], error: error.toString() };
  }
}

/**
 * Adds one public holiday to the Holidays sheet
 */
function addHoliday(holidayData) {
  try {
    const input = holidayData || {};
    const date = toDateOrNull_(input.date);
    const name = String(input.name || '').trim();

    if (!date) return { success: false, error: 'Enter a valid holiday date.' };
    if (!name) return { success: false, error: 'Enter a name for the holiday.' };

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.HOLIDAYS_SHEET);
    if (!sheet) {
      return { success: false, error: 'Holidays sheet not found. Run "Setup Leave System" first.' };
    }

    const key = formatDateKey_(date);
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const existing = toDateOrNull_(data[i][0]);
      if (existing && formatDateKey_(existing) === key &&
          String(data[i][1] || '').trim().toLowerCase() === name.toLowerCase()) {
        return { success: false, error: name + ' is already recorded on ' + key + '.' };
      }
    }

    sheet.appendRow(sanitizeRowValues_([date, name, isYes_(input.repeatsAnnually) ? 'Yes' : 'No']));

    return { success: true, message: 'Added ' + name + ' on ' + key + '.' };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Removes a public holiday matched on its date and name
 */
function removeHoliday(dateKey, name) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.HOLIDAYS_SHEET);
    if (!sheet) {
      return { success: false, error: 'Holidays sheet not found. Run "Setup Leave System" first.' };
    }

    const target = String(dateKey || '').trim();
    const wanted = String(name || '').trim().toLowerCase();
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      const date = toDateOrNull_(data[i][0]);
      if (!date || formatDateKey_(date) !== target) continue;
      const rowName = String(data[i][1] || '').trim();
      if (wanted && rowName.toLowerCase() !== wanted) continue;

      sheet.deleteRow(i + 1);
      return { success: true, message: 'Removed ' + (rowName || 'holiday') + ' on ' + target + '.' };
    }

    return { success: false, error: 'No holiday matching ' + (target || '(no date)') + ' was found.' };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Builds the day-counting context once: the configured working week plus every
 * configured holiday, read in a single batch so a caller can count any number
 * of date ranges without touching the sheet again.
 */
function getLeaveCalendar_() {
  const week = getWorkingWeek();
  const holidayResult = getHolidays();
  const holidays = holidayResult.holidays || [];

  const byDate = {};
  const byMonthDay = {};
  holidays.forEach(function(holiday) {
    if (holiday.repeatsAnnually) byMonthDay[holiday.monthDay] = holiday.name;
    else byDate[holiday.date] = holiday.name;
  });

  return {
    workingDays: week.days,
    workingWeekLabel: week.label,
    workingWeekConfigured: week.configured,
    holidayCount: holidays.length,
    holidaysByDate: byDate,
    holidaysByMonthDay: byMonthDay
  };
}

/**
 * Returns the holiday name when a date is a configured holiday, otherwise ''
 */
function holidayNameOn_(date, calendar) {
  const key = formatDateKey_(date);
  if (calendar.holidaysByDate[key]) return calendar.holidaysByDate[key];
  return calendar.holidaysByMonthDay[key.substring(5)] || '';
}

/**
 * Counts the leave days in an inclusive date range using the configured working
 * week and skipping configured public holidays. Returns the working dates
 * themselves and the holidays that were skipped, so a shorter-than-expected
 * count can be explained rather than guessed at.
 */
function countLeaveDays_(start, end, calendar) {
  const cal = calendar || getLeaveCalendar_();
  const cursor = new Date(start.getFullYear(), start.getMonth(), start.getDate());
  const last = new Date(end.getFullYear(), end.getMonth(), end.getDate());
  const dates = [];
  const holidaysSkipped = [];
  let nonWorkingDays = 0;

  while (cursor <= last) {
    if (cal.workingDays.indexOf(cursor.getDay()) === -1) {
      nonWorkingDays++;
    } else {
      const holidayName = holidayNameOn_(cursor, cal);
      if (holidayName) {
        holidaysSkipped.push({ date: formatDateKey_(cursor), name: holidayName });
      } else {
        dates.push(new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate()));
      }
    }
    cursor.setDate(cursor.getDate() + 1);
  }

  return {
    days: dates.length,
    dates: dates,
    holidaysSkipped: holidaysSkipped,
    nonWorkingDays: nonWorkingDays
  };
}

/**
 * Reads a sheet value or an ISO string as a date with the time stripped,
 * or null when it is not a date at all
 */
function toDateOrNull_(value) {
  if (value instanceof Date) {
    return isNaN(value.getTime()) ? null : new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }

  const text = String(value == null ? '' : value).trim();
  if (!text) return null;

  const iso = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(text);
  if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));

  const parsed = new Date(text);
  return isNaN(parsed.getTime()) ? null : new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
}

/**
 * Formats a date as yyyy-MM-dd from its own calendar fields, so a date read
 * from a sheet keeps the day it was entered on
 */
function formatDateKey_(date) {
  const month = String(date.getMonth() + 1);
  const day = String(date.getDate());
  return date.getFullYear() + '-' +
    (month.length < 2 ? '0' + month : month) + '-' +
    (day.length < 2 ? '0' + day : day);
}

/**
 * Reads a spreadsheet or checkbox value as a yes/no flag
 */
function isYes_(value) {
  return /^(yes|y|true|1)$/i.test(String(value == null ? '' : value).trim());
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

    // Count leave days against the configured working week, skipping the
    // public holidays the user has recorded.
    const start = toDateOrNull_(startDate);
    const end = toDateOrNull_(endDate);

    if (!start || !end) {
      throw new Error('Start and end dates must be valid dates');
    }
    if (end < start) {
      throw new Error('The end date cannot be before the start date');
    }

    const calendar = getLeaveCalendar_();
    const counted = countLeaveDays_(start, end, calendar);
    const daysRequested = counted.days;
    if (daysRequested === 0) {
      throw new Error('The selected range contains no leave days for the ' +
        calendar.workingWeekLabel + ' working week' +
        (counted.holidaysSkipped.length > 0 ? ' once public holidays are excluded' : ''));
    }

    // Refuse requests the employee cannot cover
    const available = getAvailableBalance_(employeeId, leaveType);
    if (available !== null && daysRequested > available) {
      throw new Error(
        `Not enough ${leaveType} balance: ${daysRequested} working day(s) requested, ${available} available`
      );
    }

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

    // Notify the manager. A failed notification does not invalidate the request,
    // but it must never be reported as sent.
    const notified = sendManagerNotification(employee['Manager Email'], requestId, employee, {
      leaveType: leaveType,
      startDate: startDate,
      endDate: endDate,
      reason: reason,
      daysRequested: daysRequested
    });

    return {
      success: true,
      requestId: requestId,
      daysRequested: daysRequested,
      holidaysExcluded: counted.holidaysSkipped,
      managerNotified: notified.sent,
      message: `Leave request ${requestId} submitted for ${daysRequested} leave day(s) ` +
               `on a ${calendar.workingWeekLabel} working week` +
               (counted.holidaysSkipped.length > 0
                 ? `, excluding ${counted.holidaysSkipped.length} public holiday(s). `
                 : '. ') +
               (notified.sent
                 ? `${employee['Manager Email']} has been notified by email.`
                 : `Manager not notified by email (${notified.reason}).`)
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Returns the available balance for an employee/leave type,
 * or null when no balance row exists (nothing to validate against)
 */
function getAvailableBalance_(employeeId, leaveType) {
  try {
    const balancesSheet = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName(CONFIG.LEAVE_BALANCES_SHEET);
    if (!balancesSheet || balancesSheet.getLastRow() < 2) return null;

    const data = balancesSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === employeeId && data[i][2] === leaveType) {
        const available = Number(data[i][6]);
        return isNaN(available) ? null : available;
      }
    }
  } catch (e) {
    return null;
  }

  return null;
}

/**
 * Generates a unique request ID
 */
function generateRequestId() {
  return nextRecordId_('LR', CONFIG.LEAVE_REQUESTS_SHEET, 6);
}

/**
 * Updates leave balance
 */
function updateLeaveBalance(employeeId, leaveType, takenDays, pendingDays) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const balancesSheet = spreadsheet.getSheetByName(CONFIG.LEAVE_BALANCES_SHEET);

    const data = balancesSheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[0] === employeeId && row[2] === leaveType) {
        const entitlement = row[3];
        const currentTaken = row[4] + takenDays;
        const currentPending = row[5] + pendingDays;
        const available = entitlement - currentTaken - currentPending;

        // Taken, Pending, Available and Last Updated in one write
        balancesSheet.getRange(i + 1, 5, 1, 4)
          .setValues([[currentTaken, currentPending, available, new Date()]]);

        break;
      }
    }

  } catch (error) {
    console.error('Error updating leave balance:', error);
  }
}

/**
 * Emails the manager about a new request.
 * Returns { sent, reason } — the caller must not claim a send that failed.
 */
function sendManagerNotification(managerEmail, requestId, employee, requestData) {
  const recipient = String(managerEmail || '').trim();

  if (!/^[^@\s]+@[^@\s.]+\.[^@\s]+$/.test(recipient)) {
    return { sent: false, reason: 'no valid manager email on the employee record' };
  }

  try {
    if (MailApp.getRemainingDailyQuota() < 1) {
      return { sent: false, reason: 'daily email quota exhausted' };
    }

    const subject = `Leave Request ${requestId} - ${employee['First Name']} ${employee['Last Name']}`;
    const body = `A new leave request has been submitted:

Employee: ${employee['First Name']} ${employee['Last Name']}
Leave Type: ${requestData.leaveType}
Start Date: ${requestData.startDate}
End Date: ${requestData.endDate}
Working Days: ${requestData.daysRequested}
Reason: ${requestData.reason || '(none given)'}

Please review and approve/reject this request in the LeaveFlow system.`;

    MailApp.sendEmail(recipient, subject, body);

    return { sent: true, reason: '' };

  } catch (error) {
    console.error('Error sending manager notification:', error);
    return { sent: false, reason: error.toString() };
  }
}

/**
 * Returns the configured approver addresses (empty array when unset)
 */
function getApprovers() {
  const raw = PropertiesService.getDocumentProperties().getProperty(CONFIG.APPROVERS_PROP) || '';
  return raw.split(',')
    .map(entry => entry.trim().toLowerCase())
    .filter(entry => entry.length > 0);
}

/**
 * Stores the approver list
 */
function setApprovers(list) {
  const cleaned = String(list || '')
    .split(/[,;\s]+/)
    .map(entry => entry.trim().toLowerCase())
    .filter(entry => /^[^@\s]+@[^@\s.]+\.[^@\s]+$/.test(entry));

  PropertiesService.getDocumentProperties()
    .setProperty(CONFIG.APPROVERS_PROP, cleaned.join(','));

  return { success: true, approvers: cleaned };
}

/**
 * Menu entry for editing the approver list
 */
function manageApprovers() {
  const ui = SpreadsheetApp.getUi();
  const current = getApprovers();

  const response = ui.prompt(
    'LeaveFlow Approvers',
    'Comma-separated email addresses allowed to approve or reject requests.\n' +
    'Leave blank to fall back to each request\'s assigned Manager Email.\n\n' +
    'Current: ' + (current.length ? current.join(', ') : '(none set)'),
    ui.ButtonSet.OK_CANCEL);

  if (response.getSelectedButton() !== ui.Button.OK) return;

  const result = setApprovers(response.getResponseText());
  ui.alert('Approvers Updated',
    result.approvers.length
      ? 'Approvers: ' + result.approvers.join(', ')
      : 'Approver list cleared — each request\'s Manager Email will be used instead.',
    ui.ButtonSet.OK);
}

/**
 * Identity of the person driving the add-on
 */
function getCurrentUserEmail_() {
  try {
    return String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  } catch (e) {
    return '';
  }
}

/**
 * Decides whether the current user may decide this request
 */
function canApprove_(userEmail, request) {
  if (!userEmail) {
    return { allowed: false, reason: 'LeaveFlow could not identify you, so the decision was not recorded.' };
  }

  const employeeEmail = String(request.employeeEmail || '').trim().toLowerCase();
  if (employeeEmail && employeeEmail === userEmail) {
    return { allowed: false, reason: 'You cannot approve or reject your own leave request.' };
  }

  const approvers = getApprovers();
  if (approvers.length > 0) {
    return approvers.indexOf(userEmail) !== -1
      ? { allowed: true, reason: '' }
      : { allowed: false, reason: 'You are not on the LeaveFlow approver list. Ask an administrator to add you via LeaveFlow > Manage Approvers.' };
  }

  const managerEmail = String(request.managerEmail || '').trim().toLowerCase();
  if (!managerEmail) {
    return { allowed: false, reason: 'No approver list is configured and this request has no manager email, so nobody is authorised to decide it.' };
  }

  return managerEmail === userEmail
    ? { allowed: true, reason: '' }
    : { allowed: false, reason: `Only ${request.managerEmail} can decide this request.` };
}

/**
 * Approves or rejects a leave request.
 * The approver is the signed-in user, and only authorised users may decide.
 */
function updateRequestStatus(requestId, status, comments) {
  try {
    if (status !== 'Approved' && status !== 'Rejected') {
      throw new Error('Status must be either Approved or Rejected');
    }

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const requestsSheet = spreadsheet.getSheetByName(CONFIG.LEAVE_REQUESTS_SHEET);
    if (!requestsSheet) {
      throw new Error('Leave Requests sheet not found. Run "Setup Leave System" first.');
    }

    const data = requestsSheet.getDataRange().getValues();
    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === requestId) { rowIndex = i; break; }
    }

    if (rowIndex === -1) {
      throw new Error('Request not found');
    }

    const row = data[rowIndex];
    const employeeId = row[1];
    const leaveType = row[3];
    const daysRequested = row[6];
    const currentStatus = row[8];
    const managerEmail = row[9];

    if (currentStatus !== 'Pending') {
      throw new Error(`Request ${requestId} is already ${String(currentStatus).toLowerCase()}`);
    }

    // Authorization — checked before anything is written.
    const userEmail = getCurrentUserEmail_();
    const employeesResult = getEmployees();
    const employee = employeesResult.success
      ? employeesResult.employees.find(emp => emp['Employee ID'] === employeeId)
      : null;

    const permission = canApprove_(userEmail, {
      managerEmail: managerEmail,
      employeeEmail: employee ? employee['Email'] : ''
    });

    if (!permission.allowed) {
      return { success: false, error: permission.reason };
    }

    requestsSheet.getRange(rowIndex + 1, 9, 1, 6).setValues([[
      status,
      managerEmail,
      row[10],
      new Date(),
      userEmail,
      comments || ''
    ]]);

    // Update leave balances
    if (status === 'Approved') {
      updateLeaveBalance(employeeId, leaveType, daysRequested, -daysRequested);
      updateTeamCalendar(requestId, row, getLeaveCalendar_());
    } else {
      updateLeaveBalance(employeeId, leaveType, 0, -daysRequested);
    }

    return {
      success: true,
      approvedBy: userEmail,
      message: `Request ${requestId} ${status.toLowerCase()} by ${userEmail}`
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}

/**
 * Updates team calendar with approved leave.
 * Only the days that were actually counted as leave are listed: non-working
 * weekdays and configured public holidays inside the range are left out.
 */
function updateTeamCalendar(requestId, requestRow, calendar) {
  try {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const calendarSheet = spreadsheet.getSheetByName(CONFIG.CALENDAR_SHEET);

    const employeeName = requestRow[2];
    const leaveType = requestRow[3];
    const startDate = toDateOrNull_(requestRow[4]);
    const endDate = toDateOrNull_(requestRow[5]);
    if (!startDate || !endDate) return;

    const counted = countLeaveDays_(startDate, endDate, calendar || getLeaveCalendar_());
    const calendarEntries = counted.dates.map(function(date) {
      return [date, employeeName, leaveType, 'Approved'];
    });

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
 * The shape of an accrual rule. Nothing here is applied until the user saves a
 * rule of their own: a rate of zero means "not configured", so LeaveFlow never
 * invents an entitlement.
 */
function defaultLeavePolicy_() {
  return {
    leaveType: 'Annual Leave',
    frequency: 'monthly',
    rate: 0,
    maxBalance: null,
    carryOverCap: 0,
    leaveYearStartMonth: 1,
    leaveYearStartDay: 1
  };
}

/**
 * Returns the stored accrual rule, or the unconfigured default
 */
function getLeavePolicy() {
  const policy = defaultLeavePolicy_();
  let configured = false;

  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(CONFIG.ACCRUAL_PROP);
    if (raw) {
      const stored = JSON.parse(raw);
      Object.keys(policy).forEach(function(key) {
        if (stored[key] !== undefined && stored[key] !== null && stored[key] !== '') policy[key] = stored[key];
      });
      policy.rate = Number(policy.rate);
      policy.carryOverCap = Number(policy.carryOverCap);
      policy.maxBalance = (stored.maxBalance === undefined || stored.maxBalance === null || stored.maxBalance === '')
        ? null
        : Number(stored.maxBalance);
      configured = !isNaN(policy.rate) && policy.rate > 0;
    }
  } catch (e) {
    configured = false;
  }

  return {
    success: true,
    configured: configured,
    policy: policy,
    message: configured
      ? ''
      : 'No accrual rule has been saved yet. Open LeaveFlow > Leave Settings to add one.'
  };
}

/**
 * Validates and stores an accrual rule
 */
function setLeavePolicy(policyData) {
  try {
    const input = policyData || {};
    const frequency = String(input.frequency || '').toLowerCase() === 'annual' ? 'annual' : 'monthly';

    const rate = Number(input.rate);
    if (isNaN(rate) || rate <= 0) {
      return {
        success: false,
        error: 'Enter an accrual rate greater than zero (days per ' + (frequency === 'annual' ? 'leave year' : 'month') + ').'
      };
    }

    const capBlank = input.carryOverCap === '' || input.carryOverCap === undefined || input.carryOverCap === null;
    const carryOverCap = capBlank ? 0 : Number(input.carryOverCap);
    if (isNaN(carryOverCap) || carryOverCap < 0) {
      return { success: false, error: 'The carry-over cap must be zero or more days (zero means nothing carries over).' };
    }

    const maxBlank = input.maxBalance === '' || input.maxBalance === undefined || input.maxBalance === null;
    const maxBalance = maxBlank ? null : Number(input.maxBalance);
    if (!maxBlank && (isNaN(maxBalance) || maxBalance <= 0)) {
      return { success: false, error: 'The maximum balance must be greater than zero, or left blank for no maximum.' };
    }

    const month = parseInt(input.leaveYearStartMonth, 10);
    if (isNaN(month) || month < 1 || month > 12) {
      return { success: false, error: 'Choose the month your leave year starts in.' };
    }

    const day = parseInt(input.leaveYearStartDay, 10);
    if (isNaN(day) || day < 1 || day > 31) {
      return { success: false, error: 'The leave year start day must be between 1 and 31.' };
    }

    const policy = {
      leaveType: String(input.leaveType || '').trim() || 'Annual Leave',
      frequency: frequency,
      rate: rate,
      maxBalance: maxBalance,
      carryOverCap: carryOverCap,
      leaveYearStartMonth: month,
      leaveYearStartDay: day
    };

    PropertiesService.getDocumentProperties()
      .setProperty(CONFIG.ACCRUAL_PROP, JSON.stringify(policy));

    return {
      success: true,
      policy: policy,
      message: 'Accrual rule saved: ' + rate + ' day(s) per ' + (frequency === 'annual' ? 'leave year' : 'month') +
        ' of ' + policy.leaveType + ', leave year starting ' + day + ' ' + monthName_(month) +
        ', carry-over capped at ' + carryOverCap + ' day(s)' +
        (maxBalance === null ? ', no maximum balance.' : ', maximum balance ' + maxBalance + ' day(s).')
    };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Month name for a 1-12 month number
 */
function monthName_(month) {
  const names = ['January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December'];
  return names[month - 1] || String(month);
}

/**
 * Builds a date inside a month, clamping the day to the length of that month
 */
function dateInMonth_(year, monthIndex, day) {
  const lastDay = new Date(year, monthIndex + 1, 0).getDate();
  return new Date(year, monthIndex, Math.min(day, lastDay));
}

/**
 * Start of the leave year containing asOf, for the configured leave-year start
 */
function leaveYearStartFor_(asOf, policy) {
  const monthIndex = policy.leaveYearStartMonth - 1;
  const start = dateInMonth_(asOf.getFullYear(), monthIndex, policy.leaveYearStartDay);
  if (start > asOf) return dateInMonth_(asOf.getFullYear() - 1, monthIndex, policy.leaveYearStartDay);
  return start;
}

/**
 * Whole months between two dates, never negative
 */
function completedMonths_(from, to) {
  let months = (to.getFullYear() - from.getFullYear()) * 12 + (to.getMonth() - from.getMonth());
  if (to.getDate() < from.getDate()) months--;
  return months > 0 ? months : 0;
}

/**
 * Rounds a day figure to two decimal places
 */
function roundDays_(value) {
  return Math.round(value * 100) / 100;
}

/**
 * Accrued entitlement for one employee in the leave year containing asOf.
 * A monthly rule credits the rate for each completed month of service inside
 * the leave year. An annual rule credits the full rate to someone already
 * employed at the leave-year start, and pro-rates by completed months for
 * someone who joined part-way through it. The basis string states which
 * calculation was used so the figure can be checked.
 */
function computeAccrual_(employeeStart, policy, asOf) {
  const leaveYearStart = leaveYearStartFor_(asOf, policy);
  const nextLeaveYearStart = dateInMonth_(
    leaveYearStart.getFullYear() + 1, leaveYearStart.getMonth(), policy.leaveYearStartDay);
  const accrualStart = employeeStart > leaveYearStart ? employeeStart : leaveYearStart;

  if (asOf < employeeStart) {
    return {
      accrued: 0,
      leaveYearStart: leaveYearStart,
      nextLeaveYearStart: nextLeaveYearStart,
      basis: 'Employment starts on ' + formatDateKey_(employeeStart) +
        ', after ' + formatDateKey_(asOf) + ', so nothing has accrued yet.'
    };
  }

  let accrued;
  let basis;

  if (policy.frequency === 'annual') {
    const months = Math.min(completedMonths_(accrualStart, nextLeaveYearStart), 12);
    accrued = roundDays_(policy.rate * months / 12);
    basis = policy.rate + ' day(s) per leave year x ' + months + '/12 month(s) of the leave year starting ' +
      formatDateKey_(leaveYearStart);
  } else {
    const months = Math.min(completedMonths_(accrualStart, asOf), 12);
    accrued = roundDays_(policy.rate * months);
    basis = policy.rate + ' day(s) per month x ' + months + ' completed month(s) since ' +
      formatDateKey_(accrualStart);
  }

  return {
    accrued: accrued,
    leaveYearStart: leaveYearStart,
    nextLeaveYearStart: nextLeaveYearStart,
    basis: basis
  };
}

/**
 * Totals approved leave per employee for one leave type inside a leave year,
 * in a single batched read of the Leave Requests sheet
 */
function approvedLeaveByEmployee_(leaveType, from, toExclusive) {
  const totals = {};

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.LEAVE_REQUESTS_SHEET);
  if (!sheet) return totals;

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][3]) !== leaveType) continue;
    if (String(data[i][8]) !== 'Approved') continue;

    const start = toDateOrNull_(data[i][4]);
    if (!start || start < from || start >= toExclusive) continue;

    const days = Number(data[i][6]);
    if (isNaN(days)) continue;

    const employeeId = data[i][1];
    totals[employeeId] = roundDays_((totals[employeeId] || 0) + days);
  }

  return totals;
}

/**
 * Computes an employee's accrued entitlement as of a date, from their recorded
 * start date and the configured accrual rule. Every figure comes from the
 * sheets: a missing start date or an unconfigured rule is reported rather than
 * replaced with an assumption.
 */
function calculateAccruedEntitlement(employeeId, asOfDate) {
  try {
    const policyResult = getLeavePolicy();
    if (!policyResult.configured) {
      return {
        success: false,
        error: 'Leave accrual is not configured. Open LeaveFlow > Leave Settings and save an accrual rule first.'
      };
    }
    const policy = policyResult.policy;

    const employeesResult = getEmployees();
    if (!employeesResult.success) {
      return { success: false, error: employeesResult.error };
    }

    const employee = employeesResult.employees.find(function(emp) {
      return emp['Employee ID'] === employeeId;
    });
    if (!employee) {
      return { success: false, error: 'Employee ' + employeeId + ' was not found on the Employees sheet.' };
    }

    const employeeName = `${employee['First Name']} ${employee['Last Name']}`.trim();
    const startDate = toDateOrNull_(employee['Start Date']);
    if (!startDate) {
      return {
        success: false,
        error: employeeName + ' has no Start Date on the Employees sheet, so accrual cannot be calculated.'
      };
    }

    const asOf = toDateOrNull_(asOfDate) || new Date();
    const accrual = computeAccrual_(startDate, policy, asOf);

    let accrued = accrual.accrued;
    let cappedByMaximum = false;
    if (policy.maxBalance !== null && accrued > policy.maxBalance) {
      accrued = policy.maxBalance;
      cappedByMaximum = true;
    }

    const taken = approvedLeaveByEmployee_(policy.leaveType, accrual.leaveYearStart, accrual.nextLeaveYearStart);
    const takenDays = roundDays_(taken[employeeId] || 0);
    const leaveYearEnd = new Date(
      accrual.nextLeaveYearStart.getFullYear(),
      accrual.nextLeaveYearStart.getMonth(),
      accrual.nextLeaveYearStart.getDate() - 1);

    return {
      success: true,
      employeeId: employeeId,
      employeeName: employeeName,
      leaveType: policy.leaveType,
      startDate: formatDateKey_(startDate),
      asOf: formatDateKey_(asOf),
      leaveYearStart: formatDateKey_(accrual.leaveYearStart),
      leaveYearEnd: formatDateKey_(leaveYearEnd),
      accruedDays: accrued,
      takenDays: takenDays,
      remainingDays: roundDays_(accrued - takenDays),
      cappedByMaximum: cappedByMaximum,
      basis: accrual.basis + (cappedByMaximum ? ', capped at the ' + policy.maxBalance + '-day maximum balance' : ''),
      message: employeeName + ' has accrued ' + accrued + ' day(s) of ' + policy.leaveType +
        ' as of ' + formatDateKey_(asOf) + ' and has taken ' + takenDays +
        ' approved day(s) in the leave year starting ' + formatDateKey_(accrual.leaveYearStart) + '.'
    };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Applies accrual and carry-over to the Leave Balances sheet.
 * Destructive: it rewrites Entitlement, Taken, Pending and Available for every
 * balance row of the configured leave type, so it confirms first, naming the
 * sheet and the row count. Unused balance above the carry-over cap is
 * forfeited, and the forfeited total is reported rather than dropped silently.
 */
function applyAccrualAndCarryOver() {
  try {
    const policyResult = getLeavePolicy();
    if (!policyResult.configured) {
      return {
        success: false,
        error: 'Leave accrual is not configured. Open LeaveFlow > Leave Settings and save an accrual rule first.'
      };
    }
    const policy = policyResult.policy;

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const balancesSheet = spreadsheet.getSheetByName(CONFIG.LEAVE_BALANCES_SHEET);
    if (!balancesSheet) {
      return { success: false, error: 'Leave Balances sheet not found. Run "Setup Leave System" first.' };
    }

    const data = balancesSheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: false, error: 'The Leave Balances sheet has no balance rows yet.' };
    }

    const employeesResult = getEmployees();
    if (!employeesResult.success) {
      return { success: false, error: employeesResult.error };
    }

    const startDates = {};
    employeesResult.employees.forEach(function(employee) {
      startDates[employee['Employee ID']] = toDateOrNull_(employee['Start Date']);
    });

    const asOf = new Date();
    const leaveYearStart = leaveYearStartFor_(asOf, policy);
    const nextLeaveYearStart = dateInMonth_(
      leaveYearStart.getFullYear() + 1, leaveYearStart.getMonth(), policy.leaveYearStartDay);
    const takenByEmployee = approvedLeaveByEmployee_(policy.leaveType, leaveYearStart, nextLeaveYearStart);

    const rows = data.slice(1);
    const planned = [];
    const skipped = [];
    let carriedTotal = 0;
    let forfeitedTotal = 0;

    rows.forEach(function(row, index) {
      if (String(row[2]) !== policy.leaveType) return;

      const employeeId = row[0];
      const startDate = startDates[employeeId];
      if (!startDate) {
        skipped.push(String(row[1] || employeeId) + ' (no start date on the Employees sheet)');
        return;
      }

      const accrual = computeAccrual_(startDate, policy, asOf);
      const previousAvailable = Number(row[6]);
      const unused = isNaN(previousAvailable) ? 0 : Math.max(previousAvailable, 0);
      const carriedOver = Math.min(unused, policy.carryOverCap);
      let forfeited = roundDays_(unused - carriedOver);

      let entitlement = roundDays_(accrual.accrued + carriedOver);
      if (policy.maxBalance !== null && entitlement > policy.maxBalance) {
        forfeited = roundDays_(forfeited + entitlement - policy.maxBalance);
        entitlement = policy.maxBalance;
      }

      const pending = Number(row[5]);
      const pendingDays = isNaN(pending) ? 0 : pending;
      const takenDays = roundDays_(takenByEmployee[employeeId] || 0);

      carriedTotal = roundDays_(carriedTotal + carriedOver);
      forfeitedTotal = roundDays_(forfeitedTotal + forfeited);

      planned.push({
        index: index,
        entitlement: entitlement,
        taken: takenDays,
        pending: pendingDays,
        available: roundDays_(entitlement - takenDays - pendingDays)
      });
    });

    if (planned.length === 0) {
      return {
        success: false,
        error: 'No ' + policy.leaveType + ' balance row could be updated' +
          (skipped.length > 0 ? ': ' + skipped.join('; ') : '.')
      };
    }

    const confirmation = confirmBalanceRewrite_(
      CONFIG.LEAVE_BALANCES_SHEET, planned.length, forfeitedTotal, policy);
    if (!confirmation.proceed) {
      return { success: false, cancelled: true, error: confirmation.message, message: confirmation.message };
    }

    planned.forEach(function(update) {
      const row = rows[update.index];
      row[3] = update.entitlement;
      row[4] = update.taken;
      row[5] = update.pending;
      row[6] = update.available;
      row[7] = new Date();
    });

    balancesSheet.getRange(2, 1, rows.length, data[0].length).setValues(rows);

    const message = planned.length + ' ' + policy.leaveType + ' balance row(s) updated for the leave year starting ' +
      formatDateKey_(leaveYearStart) + '. ' + carriedTotal + ' day(s) carried over within the ' +
      policy.carryOverCap + '-day cap; ' + forfeitedTotal + ' day(s) forfeited above it' +
      (policy.maxBalance === null ? '' : ' or above the ' + policy.maxBalance + '-day maximum balance') + '.' +
      (skipped.length > 0 ? ' Skipped: ' + skipped.join('; ') + '.' : '');

    const ui = getUiSafe_();
    if (ui) ui.alert('Accrual applied', message, ui.ButtonSet.OK);

    return {
      success: true,
      rowsUpdated: planned.length,
      carriedOverDays: carriedTotal,
      forfeitedDays: forfeitedTotal,
      skipped: skipped,
      message: message
    };

  } catch (error) {
    return { success: false, error: error.toString() };
  }
}

/**
 * Guards the balance rewrite that accrual and carry-over perform.
 * Same contract as confirmDestructiveSetup_: { proceed, message }, and without
 * a UI context nothing is overwritten.
 */
function confirmBalanceRewrite_(sheetName, rowCount, forfeitedDays, policy) {
  const ui = getUiSafe_();

  if (!ui) {
    return {
      proceed: false,
      message: 'Accrual was not applied: ' + rowCount + ' row(s) on the "' + sheetName +
        '" sheet would be overwritten and there is no UI available to confirm it. ' +
        'Run "Apply Accrual and Carry-Over" from the LeaveFlow menu.'
    };
  }

  const response = ui.alert('Rewrite ' + rowCount + ' leave balance row(s)?',
    'Applying accrual and carry-over overwrites Entitlement, Taken, Pending, Available ' +
    'and Last Updated on ' + rowCount + ' row' + (rowCount === 1 ? '' : 's') +
    ' of the "' + sheetName + '" sheet.\n\n' +
    'Unused balance carries over up to ' + policy.carryOverCap + ' day(s) per employee. ' +
    forfeitedDays + ' day(s) in total will be forfeited above that cap and cannot be recovered.\n\n' +
    'This cannot be undone. Continue?',
    ui.ButtonSet.YES_NO);

  if (response !== ui.Button.YES) {
    return { proceed: false, message: 'Accrual was not applied. No data was changed.' };
  }

  return { proceed: true, message: '' };
}

/**
 * Everything the settings dialog and the sidebar need about leave rules,
 * in one round trip
 */
function getLeaveSettings() {
  const week = getWorkingWeek();
  const holidayResult = getHolidays();
  const policyResult = getLeavePolicy();
  const leaveTypesResult = getLeaveTypes();

  return {
    success: true,
    workingWeek: week,
    weekdayNames: WEEKDAY_NAMES,
    holidays: holidayResult.holidays || [],
    holidaysConfigured: holidayResult.configured === true,
    holidaysMessage: holidayResult.message || holidayResult.error || '',
    policy: policyResult.policy,
    policyConfigured: policyResult.configured,
    policyMessage: policyResult.message,
    leaveTypes: (leaveTypesResult.success ? leaveTypesResult.leaveTypes : []).map(function(type) {
      return String(type['Leave Type'] || '');
    })
  };
}

/**
 * Opens the leave rules settings dialog
 */
function showLeaveSettings() {
  const html = HtmlService.createTemplateFromFile('leave-settings')
    .evaluate()
    .setWidth(480)
    .setHeight(560);

  SpreadsheetApp.getUi().showModalDialog(html, 'LeaveFlow Settings');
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
 * Builds the leave report from the Leave Requests and Leave Balances sheets.
 *
 * This used to be a menu item that opened an alert announcing the feature
 * as unavailable, then listed the three sheets the user could go and read
 * for themselves. The point of a report is not to be told where the raw rows are:
 * it is to see leave per employee and per type, with balances alongside,
 * without doing the arithmetic by hand.
 *
 * Nothing is invented. Every figure comes from rows already in the sheet, and
 * where there is nothing to report it says so rather than showing a confident
 * zero.
 */
function buildLeaveReport(options) {
  var settings = options || {};
  var requestsResult = getLeaveRequests(null);
  if (!requestsResult.success) {
    return { success: false, error: requestsResult.error };
  }

  var requests = requestsResult.requests || [];
  var year = settings.year ? Number(settings.year) : null;

  // Approved leave is what has actually been consumed. Pending is kept separate
  // because committing to it is a decision nobody has made yet.
  var perEmployee = {};
  var perType = {};
  var counted = 0;
  var skippedNoDays = 0;

  requests.forEach(function (request) {
    var status = String(request.Status || '').trim();
    var name = String(request['Employee Name'] || '').trim() || '(unnamed)';
    var id = String(request['Employee ID'] || '').trim();
    var type = String(request['Leave Type'] || '').trim() || '(no type)';
    var days = Number(request['Days Requested']);

    if (!isFinite(days) || days <= 0) { skippedNoDays++; return; }

    if (year) {
      var start = request['Start Date'];
      var startYear = leaveIsDate_(start) ? start.getFullYear() : null;
      if (startYear !== null && startYear !== year) return;
    }

    var key = id || name;
    if (!perEmployee[key]) {
      perEmployee[key] = { employeeId: id, name: name, approved: 0, pending: 0, rejected: 0, requests: 0 };
    }
    if (!perType[type]) perType[type] = { type: type, approved: 0, pending: 0 };

    perEmployee[key].requests++;
    counted++;

    if (/^approved$/i.test(status)) {
      perEmployee[key].approved += days;
      perType[type].approved += days;
    } else if (/^pending$/i.test(status)) {
      perEmployee[key].pending += days;
      perType[type].pending += days;
    } else if (/^(rejected|declined)$/i.test(status)) {
      perEmployee[key].rejected += days;
    }
  });

  // Balances are read from the balances sheet rather than recomputed, so the
  // report cannot disagree with what the rest of the add-on shows.
  var balancesSheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.LEAVE_BALANCES_SHEET);
  var balances = [];
  if (balancesSheet && balancesSheet.getLastRow() > 1) {
    var rows = balancesSheet.getRange(2, 1, balancesSheet.getLastRow() - 1, 8).getValues();
    rows.forEach(function (row) {
      if (!row[0] && !row[1]) return;
      balances.push({
        employeeId: String(row[0] || ''), name: String(row[1] || ''),
        leaveType: String(row[2] || ''), entitlement: Number(row[3]) || 0,
        taken: Number(row[4]) || 0, pending: Number(row[5]) || 0,
        available: Number(row[6]) || 0
      });
    });
  }

  return {
    success: true,
    year: year,
    requestsRead: requests.length,
    requestsCounted: counted,
    skippedNoDays: skippedNoDays,
    employees: Object.keys(perEmployee).map(function (k) { return perEmployee[k]; })
      .sort(function (a, b) { return b.approved - a.approved; }),
    byType: Object.keys(perType).map(function (k) { return perType[k]; })
      .sort(function (a, b) { return b.approved - a.approved; }),
    balances: balances
  };
}

/**
 * True when a cell holds a real Date. instanceof is unreliable across contexts.
 */
function leaveIsDate_(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}

/**
 * Writes the report to its own sheet, so it can be kept, printed and shared.
 */
function writeLeaveReport(options) {
  var report = buildLeaveReport(options);
  if (!report.success) return report;

  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var name = 'Leave Report';
  var sheet = spreadsheet.getSheetByName(name);
  if (sheet) { sheet.clear(); } else { sheet = spreadsheet.insertSheet(name); }

  var rows = [];
  rows.push(['Leave report' + (report.year ? ' for ' + report.year : ''), '', '', '', '']);
  rows.push(['Generated', Utilities.formatDate(new Date(), userTimeZone_(), 'yyyy-MM-dd HH:mm'), '', '', '']);
  rows.push(['', '', '', '', '']);

  var employeesHeaderRow = rows.length + 1;
  rows.push(['Days by employee', '', '', '', '']);
  rows.push(['Employee ID', 'Employee', 'Approved days', 'Pending days', 'Requests']);
  if (report.employees.length) {
    report.employees.forEach(function (e) {
      rows.push([e.employeeId, e.name, e.approved, e.pending, e.requests]);
    });
  } else {
    rows.push(['', 'No leave request carries a day count yet.', '', '', '']);
  }

  rows.push(['', '', '', '', '']);
  var typeHeaderRow = rows.length + 1;
  rows.push(['Days by leave type', '', '', '', '']);
  rows.push(['Leave type', 'Approved days', 'Pending days', '', '']);
  if (report.byType.length) {
    report.byType.forEach(function (t) { rows.push([t.type, t.approved, t.pending, '', '']); });
  } else {
    rows.push(['No leave type has been recorded yet.', '', '', '', '']);
  }

  rows.push(['', '', '', '', '']);
  var balanceHeaderRow = rows.length + 1;
  rows.push(['Balances', '', '', '', '']);
  rows.push(['Employee', 'Leave type', 'Entitlement', 'Taken', 'Available']);
  if (report.balances.length) {
    report.balances.forEach(function (b) {
      rows.push([b.name || b.employeeId, b.leaveType, b.entitlement, b.taken, b.available]);
    });
  } else {
    rows.push(['No balance has been set up yet.', '', '', '', '']);
  }

  if (report.skippedNoDays) {
    rows.push(['', '', '', '', '']);
    rows.push([report.skippedNoDays + ' request(s) were left out because they carry no day count.', '', '', '', '']);
  }

  sheet.getRange(1, 1, rows.length, 5).setValues(rows.map(sanitizeLeaveRow_));
  [1, employeesHeaderRow, employeesHeaderRow + 1, typeHeaderRow, typeHeaderRow + 1,
   balanceHeaderRow, balanceHeaderRow + 1].forEach(function (r) {
    if (r > 0 && r <= rows.length) sheet.getRange(r, 1, 1, 5).setFontWeight('bold');
  });
  sheet.autoResizeColumns(1, 5);
  SpreadsheetApp.setActiveSheet(sheet);

  report.sheetName = name;
  report.message = report.requestsCounted + ' request(s) summarised for ' +
    report.employees.length + ' employee(s) on the "' + name + '" sheet.';
  return report;
}

/**
 * Escapes a leading =, + or @ so a name typed into the sheet cannot arrive in
 * the report as a live formula.
 */
function sanitizeLeaveRow_(row) {
  return row.map(function (cell) {
    if (typeof cell !== 'string') return cell;
    if (/^[+-]?[0-9]+([.][0-9]+)?$/.test(cell.trim())) return cell;
    return /^[ ]*[=+@-]/.test(cell) ? String.fromCharCode(39) + cell : cell;
  });
}

/**
 * Menu entry for the report.
 */
function generateReports() {
  var ui = SpreadsheetApp.getUi();
  var result;

  try {
    result = writeLeaveReport({});
  } catch (error) {
    ui.alert('Leave Reports', 'That did not finish: ' + (error && error.message ? error.message : error), ui.ButtonSet.OK);
    return;
  }

  if (!result || result.success === false) {
    ui.alert('Leave Reports', String((result && result.error) || 'The report could not be built.'), ui.ButtonSet.OK);
    return;
  }

  ui.alert('Leave Reports', result.message, ui.ButtonSet.OK);
}


/**
 * Returns the next sequential record ID for a sheet.
 * Takes the highest suffix already present in the sheet's ID column and the
 * highest ever issued (persisted in document properties), then adds one — so
 * an ID is never reused, even after rows are deleted or when two records are
 * created in the same millisecond.
 */
function nextRecordId_(prefix, sheetName, padding) {
  let max = 0;

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (sheet && sheet.getLastRow() > 1) {
      const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
      for (let i = 0; i < values.length; i++) {
        const id = String(values[i][0] || '');
        if (id.indexOf(prefix) === 0) {
          const n = parseInt(id.substring(prefix.length), 10);
          if (!isNaN(n) && n > max) max = n;
        }
      }
    }
  } catch (e) {
    // Sheet unavailable (e.g. trigger context); the counter alone still holds.
  }

  const props = PropertiesService.getDocumentProperties();
  const key = 'LEAVEFLOW_SEQ_' + prefix;
  const issued = parseInt(props.getProperty(key) || '0', 10);
  if (!isNaN(issued) && issued > max) max = issued;

  const next = max + 1;
  props.setProperty(key, String(next));

  return prefix + String(next).padStart(padding, '0');
}

/**
 * Returns the spreadsheet UI, or null when there is no UI context
 * (installable triggers, API executions). Callers must treat null as
 * "cannot ask the user".
 */
function getUiSafe_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null;
  }
}

/**
 * Guards setup routines that rebuild sheets from scratch.
 * Returns { proceed: boolean, message: string }. Setup is silent on first
 * run (nothing to lose). When sheets already hold data the user must
 * confirm; without a UI context we never destroy data.
 */
function confirmDestructiveSetup_(spreadsheet, sheetNames) {
  const populated = [];

  sheetNames.forEach(function(name) {
    const sheet = spreadsheet.getSheetByName(name);
    if (!sheet) return;
    const rows = sheet.getLastRow() - 1;
    if (rows > 0) {
      populated.push('• ' + name + ' — ' + rows + ' row' + (rows === 1 ? '' : 's'));
    }
  });

  if (populated.length === 0) {
    return { proceed: true, message: '' };
  }

  const ui = getUiSafe_();
  if (!ui) {
    return {
      proceed: false,
      message: 'Setup aborted: existing data was found and there is no UI ' +
        'available to confirm erasing it. Run Setup from the LeaveFlow menu.'
    };
  }

  const response = ui.alert('Existing data will be erased',
    'Setup rebuilds these sheets from scratch. The following data will be ' +
    'permanently erased and replaced with sample rows:\n\n' +
    populated.join('\n') +
    '\n\nThis cannot be undone. Continue?',
    ui.ButtonSet.YES_NO);

  if (response !== ui.Button.YES) {
    return { proceed: false, message: 'Setup cancelled. No data was changed.' };
  }

  return { proceed: true, message: '' };
}

/**
 * Helper function to include HTML files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Menu wrapper for applyAccrualAndCarryOver.
 *
 * applyAccrualAndCarryOver is a sidebar API function: it hands a result object back to
 * google.script.run. Wired straight to a menu item that object went nowhere,
 * so clicking "Apply Accrual and Carry-Over" did nothing the user could see, including
 * when it failed. This reports the outcome either way.
 */
function applyAccrualAndCarryOverFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var result;

  try {
    result = applyAccrualAndCarryOver();
  } catch (error) {
    ui.alert('Apply Accrual and Carry-Over', 'That did not finish: ' + (error && error.message ? error.message : error), ui.ButtonSet.OK);
    return;
  }

  // A declined confirmation is the user's own answer, not something to report back at them.
  if (result && result.cancelled) return;

  if (result && result.success === false) {
    ui.alert('Apply Accrual and Carry-Over', String(result.error || result.message || 'That did not complete.'), ui.ButtonSet.OK);
    return;
  }

  var note = result && (result.message || result.summary);
  ui.alert('Apply Accrual and Carry-Over', String(note || 'Done.'), ui.ButtonSet.OK);
}

/**
 * Neutralises spreadsheet formula injection on the way into a cell.
 *
 * A cell whose value starts with = + - or @ is a formula, not text. Anything
 * that reached this add-on from outside — something typed into a form, pasted
 * from a spreadsheet, imported from a file — would otherwise be written as a
 * LIVE formula: =IMPORTXML(...) can post a neighbouring cell to another site,
 * and =HYPERLINK(...) puts a link in the sheet that its owner never wrote.
 *
 * A leading apostrophe tells Sheets to store the value as literal text. The
 * apostrophe is a formatting marker, not part of the value, so what the user
 * typed is what they read back.
 */
function sanitizeCellValue_(value) {
  if (typeof value !== 'string') {
    return value;
  }
  // A plain number, signed or not, cannot be a formula. Left alone so "-2"
  // stays a number rather than becoming text.
  if (/^[+-]?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(value.trim())) {
    return value;
  }
  // The formula parser ignores leading whitespace, so look past it.
  if (/^\s*[=+\-@]/.test(value)) {
    return "'" + value;
  }
  return value;
}

/**
 * sanitizeCellValue_ across one row.
 */
function sanitizeRowValues_(row) {
  return (row || []).map(sanitizeCellValue_);
}


/**
 * The timezone the user is actually looking at.
 *
 * Session.getScriptTimeZone() returns whatever the manifest pins, which is one
 * fixed zone for every user. The spreadsheet's own zone is the one the reader
 * set and the one the sheet displays, so timestamps are rendered in that.
 */
function userTimeZone_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss.getSpreadsheetTimeZone();
  } catch (error) {
    // no active spreadsheet; fall back below
  }
  return Session.getScriptTimeZone();
}
