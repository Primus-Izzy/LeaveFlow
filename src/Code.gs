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
  REPORT_SHEET: 'Leave Report',
  ANNUAL_LEAVE_TYPE: 'Annual Leave',
  SETTINGS_KEY: 'LEAVEFLOW_SETTINGS',
  // Document properties written by the owner's August 2026 version; still read when no settings are saved.
  APPROVERS_PROP: 'leaveflow.approvers',
  WORKING_WEEK_PROP: 'leaveflow.workingWeek',
  ACCRUAL_PROP: 'leaveflow.accrual',
  LAST_REQUEST_NUMBER_KEY: 'LEAVEFLOW_LAST_REQUEST_NUMBER',
  MAX_REQUEST_DAYS: 366,
  MAX_TEXT_LENGTH: 1000,
  AUTO_APPROVER: 'Automatic (no approval needed)'
};

const HEADERS = {
  EMPLOYEES: ['Employee ID', 'First Name', 'Last Name', 'Email', 'Department', 'Manager Email', 'Start Date', 'Employment Status', 'Annual Leave Entitlement'],
  LEAVE_TYPES: ['Leave Type', 'Description', 'Max Days Per Year', 'Requires Approval', 'Active'],
  REQUESTS: ['Request ID', 'Employee ID', 'Employee Name', 'Leave Type', 'Start Date', 'End Date', 'Days Requested', 'Reason', 'Status', 'Manager Email', 'Submitted Date', 'Approved Date', 'Approved By', 'Comments'],
  BALANCES: ['Employee ID', 'Employee Name', 'Leave Type', 'Leave Year', 'Entitlement', 'Taken', 'Pending', 'Available', 'Last Updated'],
  CALENDAR: ['Date', 'Employee', 'Leave Type', 'Status'],
  HOLIDAYS: ['Date', 'Holiday Name', 'Repeats Every Year']
};

const REQUIRED_REQUEST_COLUMNS = ['Request ID', 'Employee ID', 'Leave Type', 'Start Date', 'End Date', 'Status'];

const STATUS = {
  PENDING: 'Pending',
  APPROVED: 'Approved',
  REJECTED: 'Rejected',
  CANCELLED: 'Cancelled'
};

// Weekday names indexed the way JavaScript reports them (Sunday = 0 ... Saturday = 6), so a
// Sunday-Thursday working week is expressed exactly like a Monday-Friday one.
const WEEKDAY_NAMES = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

const DEFAULT_ACCRUAL = {
  leaveType: 'Annual Leave',
  frequency: 'monthly', // 'monthly' or 'annual'
  rate: 0, // days per month or per leave year; 0 means no accrual rule (nothing is invented)
  maxBalance: null, // no maximum
  carryOverCap: 0 // days that may carry over to the next leave year; 0 means none
};

const DEFAULT_SETTINGS = {
  workingDays: [1, 2, 3, 4, 5], // 0 = Sunday ... 6 = Saturday
  leaveYearStartMonth: 1, // 1 = January
  leaveYearStartDay: 1,
  accrual: DEFAULT_ACCRUAL,
  prorateNewStarters: true,
  blockInsufficientBalance: true,
  notifyManagers: true,
  notifyEmployees: true
};

/**
 * Creates menu when add-on is installed
 */
function onInstall(e) {
  onOpen(e);
}

/**
 * Creates the add-on menu. Runs in every authorization mode, so it only builds the menu.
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
    .addItem('Recalculate Balances', 'recalculateBalances')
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
    .setTitle('LeaveFlow');

  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Shows the leave request form in a dialog
 */
function showLeaveRequestForm() {
  const html = HtmlService.createTemplateFromFile('leave-request-form')
    .evaluate()
    .setWidth(460)
    .setHeight(640);

  SpreadsheetApp.getUi().showModalDialog(html, 'Submit Leave Request');
}

/**
 * Shows the team calendar (a month view of approved and pending leave)
 */
function showTeamCalendar() {
  const html = HtmlService.createTemplateFromFile('team-calendar')
    .evaluate()
    .setWidth(920)
    .setHeight(660);

  SpreadsheetApp.getUi().showModalDialog(html, 'Team Calendar');
}

/**
 * Shows the leave rules dialog: working week, leave year, accrual, holidays, approvers, email
 */
function showLeaveSettings() {
  const html = HtmlService.createTemplateFromFile('settings')
    .evaluate()
    .setWidth(500)
    .setHeight(700);

  SpreadsheetApp.getUi().showModalDialog(html, 'LeaveFlow Settings');
}

/**
 * Shows help dialog
 */
function showHelp() {
  const html = HtmlService.createTemplateFromFile('help')
    .evaluate()
    .setWidth(600)
    .setHeight(620);

  SpreadsheetApp.getUi().showModalDialog(html, 'LeaveFlow Help');
}

/**
 * Sets up the leave management system (menu command). Only missing sheets are created:
 * running it again never changes existing data.
 */
function setupLeaveSystem() {
  const ui = SpreadsheetApp.getUi();
  try {
    const result = setupSheets_();
    ui.alert('Setup Complete', result.message, ui.ButtonSet.OK);
    return result;
  } catch (error) {
    ui.alert('Setup Error', error.message, ui.ButtonSet.OK);
    return { success: false, error: error.message };
  }
}

/**
 * Same as setupLeaveSystem, without the alert (called from the sidebar and dialogs).
 */
function setupFromSidebar() {
  return setupSheets_();
}

function setupSheets_() {
  return withDocumentLock_(() => {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const timeZone = spreadsheet.getSpreadsheetTimeZone();
    const created = [];

    const employees = ensureSheet_(spreadsheet, CONFIG.EMPLOYEES_SHEET, HEADERS.EMPLOYEES, created);
    if (employees.isNew) addExampleEmployees_(employees.sheet, timeZone);
    const leaveTypes = ensureSheet_(spreadsheet, CONFIG.LEAVE_TYPES_SHEET, HEADERS.LEAVE_TYPES, created);
    if (leaveTypes.isNew) addDefaultLeaveTypes_(leaveTypes.sheet);
    const requests = ensureSheet_(spreadsheet, CONFIG.LEAVE_REQUESTS_SHEET, HEADERS.REQUESTS, created);
    if (requests.isNew) {
      requests.sheet.getRange('E2:F').setNumberFormat('yyyy-mm-dd');
      requests.sheet.getRange('K2:L').setNumberFormat('yyyy-mm-dd hh:mm');
    }
    const holidays = ensureSheet_(spreadsheet, CONFIG.HOLIDAYS_SHEET, HEADERS.HOLIDAYS, created);
    if (holidays.isNew) holidays.sheet.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
    const balances = ensureSheet_(spreadsheet, CONFIG.LEAVE_BALANCES_SHEET, HEADERS.BALANCES, created, true);
    const calendar = ensureSheet_(spreadsheet, CONFIG.CALENDAR_SHEET, HEADERS.CALENDAR, created, true);

    // The two calculated sheets are filled when they are new; existing ones are left alone.
    if (balances.isNew || calendar.isNew) {
      const ctx = loadContext_(spreadsheet);
      const data = loadData_(ctx);
      if (balances.isNew) writeBalances_(ctx, computeBalances_(ctx, data, currentLeaveYear_(ctx)));
      if (calendar.isNew) writeTeamCalendar_(ctx, data);
    }

    let message;
    if (!created.length) {
      message = 'All LeaveFlow sheets already exist, so nothing was changed.';
    } else {
      message = `Created: ${created.join(', ')}.`;
      if (employees.isNew) {
        message += '\n\nThe Employees sheet has three example employees marked "(Example)". Replace them with your team.';
      }
      message += '\n\nNext: Extensions > LeaveFlow > Open LeaveFlow.';
    }
    return { success: true, created: created, message: message };
  });
}

/**
 * Returns an existing sheet with content, or creates it (or fills an empty one) with headers.
 */
function ensureSheet_(spreadsheet, name, headers, created, calculated) {
  let sheet = spreadsheet.getSheetByName(name);
  if (sheet && sheet.getLastRow() > 0) return { sheet: sheet, isNew: false };
  if (!sheet) sheet = spreadsheet.insertSheet(name);
  writeHeaderRow_(sheet, headers);
  if (calculated) protectCalculatedSheet_(sheet);
  created.push(name);
  return { sheet: sheet, isNew: true };
}

function writeHeaderRow_(sheet, headers) {
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sheet.setFrozenRows(1);
}

/** Calculated sheets get a warning-only protection: edits are possible but will be overwritten. */
function protectCalculatedSheet_(sheet) {
  if (sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) return;
  sheet.protect()
    .setWarningOnly(true)
    .setDescription(`${sheet.getName()} is calculated by LeaveFlow from the Leave Requests sheet; edits are overwritten.`);
}

function addExampleEmployees_(sheet, timeZone) {
  const date = key => Utilities.parseDate(key, timeZone, 'yyyy-MM-dd');
  const sampleData = [
    ['EMP001', 'John', 'Smith (Example)', 'john.smith@example.com', 'Engineering', 'manager@example.com', date('2023-01-15'), 'Active', 25],
    ['EMP002', 'Jane', 'Doe (Example)', 'jane.doe@example.com', 'Marketing', 'manager@example.com', date('2023-03-01'), 'Active', 20],
    ['EMP003', 'Bob', 'Johnson (Example)', 'bob.johnson@example.com', 'Sales', 'sales.manager@example.com', date('2022-06-01'), 'Active', 22]
  ];
  sheet.getRange(2, 1, sampleData.length, sampleData[0].length).setValues(sampleData);
  sheet.getRange('G2:G').setNumberFormat('yyyy-mm-dd');
  sheet.autoResizeColumns(1, sampleData[0].length);
}

function addDefaultLeaveTypes_(sheet) {
  const leaveTypes = [
    ['Annual Leave', 'Paid vacation time', 25, 'Yes', 'Yes'],
    ['Sick Leave', 'Medical leave', 10, 'No', 'Yes'],
    ['Personal Leave', 'Personal time off', 5, 'Yes', 'Yes'],
    ['Maternity Leave', 'Maternity leave', 90, 'Yes', 'Yes'],
    ['Paternity Leave', 'Paternity leave', 14, 'Yes', 'Yes']
  ];
  sheet.getRange(2, 1, leaveTypes.length, leaveTypes[0].length).setValues(leaveTypes);
  sheet.autoResizeColumns(1, leaveTypes[0].length);
}

/**
 * Data for the sidebar and the request form. Dates are sent as text (google.script.run cannot
 * send Date objects).
 */
function getLeaveData() {
  const ctx = loadContext_();
  const missing = missingSheets_(ctx.spreadsheet);
  if (missing.length) return { setupNeeded: true, missing: missing };

  const data = loadData_(ctx);
  const year = currentLeaveYear_(ctx);
  const email = activeUserEmail_().toLowerCase();
  const activeEmployees = data.employees.filter(employee => employee.active);
  const me = email ? activeEmployees.find(employee => employee.email.toLowerCase() === email) : null;
  const access = { email: email, approvers: readApprovers_(), employees: data.employees };
  const views = data.requests.map(request => requestView_(request, ctx, access));
  const daysOff = data.requests
    .filter(request => request.status === STATUS.APPROVED)
    .reduce((sum, request) => sum + requestDaysBetween_(request, year.start, year.end, ctx), 0);

  return {
    setupNeeded: false,
    today: ctx.today,
    defaultDate: nextWorkingDay_(ctx.today, ctx),
    leaveYear: { label: year.label, rangeText: year.rangeText },
    rules: {
      workingWeek: workingWeekLabel_(ctx.settings.workingDays),
      holidayCount: ctx.holidays.count,
      accrualConfigured: ctx.settings.accrual.rate > 0,
      accrual: ctx.settings.accrual.rate > 0 ? accrualSummary_(ctx.settings.accrual) : ''
    },
    currentEmployeeId: me ? me.id : '',
    employees: activeEmployees.map(employee => ({ id: employee.id, name: employee.name, department: employee.department })),
    leaveTypes: data.leaveTypes.filter(type => type.active).map(type => ({
      name: type.name,
      description: type.description,
      requiresApproval: type.requiresApproval,
      maxDays: type.maxDays
    })),
    pending: views.filter(view => view.status === STATUS.PENDING),
    recent: views.slice().reverse().slice(0, 10),
    stats: {
      total: views.length,
      pending: views.filter(view => view.status === STATUS.PENDING).length,
      approved: views.filter(view => view.status === STATUS.APPROVED).length,
      daysOff: round2_(daysOff)
    }
  };
}

/**
 * Leave balances of one employee for the current leave year, calculated from the requests.
 */
function getLeaveBalances(employeeId) {
  const ctx = loadContext_();
  const data = loadData_(ctx);
  const employee = findEmployee_(data.employees, employeeId);
  const year = currentLeaveYear_(ctx);
  const requests = data.requests.filter(request => sameText_(request.employeeId, employee.id));
  const balances = data.leaveTypes
    .filter(type => type.active)
    .map(type => balanceFor_(employee, type, year, requests, ctx));
  return {
    employeeId: employee.id,
    employeeName: employee.name,
    leaveYear: year.label,
    rangeText: year.rangeText,
    balances: balances.map(balance => ({
      leaveType: balance.leaveType,
      entitlement: balance.entitlement,
      taken: balance.taken,
      pending: balance.pending,
      available: balance.available
    }))
  };
}

/**
 * Checks a request without saving it: working days, overlaps and the balance left afterwards.
 * Throws the same friendly errors as submitLeaveRequest.
 */
function previewLeaveRequest(requestData) {
  const ctx = loadContext_();
  const data = loadData_(ctx);
  const plan = planRequest_(requestData, ctx, data);
  return {
    days: plan.days,
    daysText: plan.halfDay ? 'Half a day (0.5 days)' : `${fmtDays_(plan.days)} (working days)`,
    balanceText: plan.balanceText,
    warning: plan.shortBy > 0 ? `This is ${fmtDays_(plan.shortBy)} more than the available balance.` : '',
    requiresApproval: plan.leaveType.requiresApproval
  };
}

/**
 * Submits a leave request
 */
function submitLeaveRequest(requestData) {
  const outcome = withDocumentLock_(() => {
    const ctx = loadContext_();
    const data = loadData_(ctx);
    const plan = planRequest_(requestData, ctx, data);
    const requestId = nextRequestId_(data.requests);
    const autoApproved = !plan.leaveType.requiresApproval;
    const status = autoApproved ? STATUS.APPROVED : STATUS.PENDING;
    const now = new Date();

    const rowNumber = appendRecord_(data.requestsTable, {
      'Request ID': requestId,
      'Employee ID': asText_(plan.employee.id),
      'Employee Name': asText_(plan.employee.name),
      'Leave Type': asText_(plan.leaveType.name),
      'Start Date': toSheetDate_(plan.startDate, ctx),
      'End Date': toSheetDate_(plan.endDate, ctx),
      'Days Requested': plan.days,
      'Reason': asText_(plan.reason),
      'Status': status,
      'Manager Email': asText_(plan.employee.managerEmail),
      'Submitted Date': now,
      'Approved Date': autoApproved ? now : '',
      'Approved By': autoApproved ? CONFIG.AUTO_APPROVER : '',
      'Comments': ''
    });

    const request = {
      rowNumber: rowNumber,
      id: requestId,
      employeeId: plan.employee.id,
      employeeName: plan.employee.name,
      leaveType: plan.leaveType.name,
      startDate: plan.startDate,
      endDate: plan.endDate,
      storedDays: plan.days,
      reason: plan.reason,
      status: status,
      managerEmail: plan.employee.managerEmail,
      comments: ''
    };
    data.requests.push(request);
    refreshCalculatedSheets_(ctx, data);
    return { ctx: ctx, plan: plan, request: request, autoApproved: autoApproved };
  });

  const request = outcome.request;
  let notice = '';
  if (outcome.ctx.settings.notifyManagers) {
    const mail = sendNotification_(request.managerEmail, managerRequestSubject_(request, outcome.autoApproved),
      managerRequestBody_(outcome.ctx, request, outcome.plan, outcome.autoApproved));
    notice = mail.sent ? ` The manager (${mail.to}) was notified by email.` : ` No email was sent: ${mail.note}.`;
  }
  const action = outcome.autoApproved ? 'recorded and approved automatically (no approval needed)' : 'submitted for approval';
  return {
    success: true,
    requestId: request.id,
    status: request.status,
    days: request.storedDays,
    message: `Leave request ${request.id} ${action}: ${fmtDays_(request.storedDays)}.${notice}`
  };
}

/**
 * Approves or rejects a pending leave request. The approver is the signed-in user, who must be
 * on the approver list (or, with no list, the manager named on the request) and cannot decide
 * their own request.
 */
function updateRequestStatus(requestId, status, comments) {
  const decision = normalizeDecision_(status);
  const note = cleanText_(comments).slice(0, CONFIG.MAX_TEXT_LENGTH);
  if (decision === STATUS.REJECTED && !note) {
    throw new Error('Please enter a reason for rejecting the request.');
  }

  const outcome = withDocumentLock_(() => {
    const ctx = loadContext_();
    const data = loadData_(ctx);
    const request = findRequest_(data.requests, requestId);
    if (request.status !== STATUS.PENDING) {
      throw new Error(`Request ${request.id} is ${describeStatus_(request.status)}; only pending requests can be approved or rejected.`);
    }
    // Authorization comes before anything is written.
    const approver = activeUserEmail_();
    const employee = data.employees.find(item => sameText_(item.id, request.employeeId)) || null;
    const permission = canApprove_(approver, { managerEmail: request.managerEmail, employeeEmail: employee ? employee.email : '' }, readApprovers_());
    if (!permission.allowed) throw new Error(permission.reason);
    setRequestCells_(data.requestsTable, request.rowNumber, {
      'Status': decision,
      'Approved Date': new Date(),
      'Approved By': asText_(approver),
      'Comments': asText_(note)
    });
    request.status = decision;
    refreshCalculatedSheets_(ctx, data);
    return { ctx: ctx, data: data, request: request, employee: employee, approver: approver };
  });

  const request = outcome.request;
  let notice = '';
  if (outcome.ctx.settings.notifyEmployees) {
    const address = outcome.employee ? outcome.employee.email : '';
    const mail = sendNotification_(address, `Your leave request ${request.id} was ${decision.toLowerCase()}`,
      employeeDecisionBody_(outcome.ctx, outcome.data, request, outcome.employee, decision, note, outcome.approver));
    notice = mail.sent ? ` ${request.employeeName} was notified by email.` : ` No email was sent: ${mail.note}.`;
  }
  return {
    success: true,
    requestId: request.id,
    status: decision,
    message: `Request ${request.id} ${decision.toLowerCase()}.${notice}`
  };
}

/**
 * Cancels a pending or approved request; the days are released from the balance.
 */
function cancelLeaveRequest(requestId) {
  const outcome = withDocumentLock_(() => {
    const ctx = loadContext_();
    const data = loadData_(ctx);
    const request = findRequest_(data.requests, requestId);
    if (request.status !== STATUS.PENDING && request.status !== STATUS.APPROVED) {
      throw new Error(`Request ${request.id} is ${describeStatus_(request.status)}; only pending or approved requests can be cancelled.`);
    }
    const user = activeUserEmail_();
    const owner = data.employees.find(item => sameText_(item.id, request.employeeId)) || null;
    const permission = canCancel_(user, { managerEmail: request.managerEmail, employeeEmail: owner ? owner.email : '' }, readApprovers_());
    if (!permission.allowed) throw new Error(permission.reason);
    const stamp = Utilities.formatDate(new Date(), ctx.timeZone, 'yyyy-MM-dd');
    const comments = [request.comments, `Cancelled by ${user} on ${stamp}`].filter(Boolean).join(' | ');
    const previousStatus = request.status;
    setRequestCells_(data.requestsTable, request.rowNumber, { 'Status': STATUS.CANCELLED, 'Comments': asText_(comments) });
    request.status = STATUS.CANCELLED;
    request.comments = comments;
    refreshCalculatedSheets_(ctx, data);
    return { ctx: ctx, request: request, previousStatus: previousStatus, user: user };
  });

  const request = outcome.request;
  let notice = '';
  if (outcome.ctx.settings.notifyManagers) {
    const mail = sendNotification_(request.managerEmail, `Leave request ${request.id} was cancelled`,
      managerCancellationBody_(outcome.ctx, request, outcome.previousStatus, outcome.user));
    notice = mail.sent ? ` The manager (${mail.to}) was notified by email.` : ` No email was sent: ${mail.note}.`;
  }
  return { success: true, requestId: request.id, status: STATUS.CANCELLED, message: `Request ${request.id} cancelled.${notice}` };
}

/**
 * Month view for the Team Calendar dialog: approved and pending leave per day.
 * @param {string} month 'yyyy-MM'; blank for the current month.
 */
function getTeamCalendar(month) {
  const ctx = loadContext_();
  const missing = missingSheets_(ctx.spreadsheet);
  if (missing.length) return { setupNeeded: true, missing: missing };

  let monthKey = cleanText_(month);
  if (monthKey && !/^\d{4}-(0[1-9]|1[0-2])$/.test(monthKey)) throw new Error('The month must look like 2024-06.');
  if (!monthKey) monthKey = ctx.today.slice(0, 7);
  const first = `${monthKey}-01`;
  const last = addDays_(`${addMonths_(monthKey, 1)}-01`, -1);

  const data = loadData_(ctx);
  const byDay = {};
  const absences = [];
  data.requests.forEach(request => {
    if (request.status !== STATUS.APPROVED && request.status !== STATUS.PENDING) return;
    if (!hasValidRange_(request) || request.endDate < first || request.startDate > last) return;
    const halfDay = isHalfDay_(request);
    const name = request.employeeName || request.employeeId;
    absences.push({
      id: request.id,
      employeeName: name,
      leaveType: request.leaveType,
      status: request.status,
      startDate: request.startDate,
      dateText: formatRange_(request.startDate, request.endDate),
      daysText: fmtDays_(requestDays_(request, ctx)) + (halfDay ? ' (half day)' : '')
    });
    for (let key = maxKey_(request.startDate, first); key <= minKey_(request.endDate, last); key = addDays_(key, 1)) {
      if (!halfDay && !isWorkingDay_(key, ctx)) continue;
      (byDay[key] = byDay[key] || []).push({ name: name, leaveType: request.leaveType, status: request.status, halfDay: halfDay });
    }
  });

  const days = [];
  for (let key = first; key <= last; key = addDays_(key, 1)) {
    days.push({
      date: key,
      day: Number(key.slice(8)),
      weekday: weekday_(key),
      workingDay: ctx.settings.workingDays.indexOf(weekday_(key)) !== -1,
      holiday: holidayName_(key, ctx),
      isToday: key === ctx.today,
      absences: (byDay[key] || []).sort((a, b) => a.name.localeCompare(b.name))
    });
  }
  absences.sort((a, b) => (a.startDate < b.startDate ? -1 : a.startDate > b.startDate ? 1 : a.employeeName.localeCompare(b.employeeName)));

  return {
    setupNeeded: false,
    month: monthKey,
    title: formatKey_(first, 'MMMM yyyy'),
    previous: addMonths_(monthKey, -1),
    next: addMonths_(monthKey, 1),
    current: ctx.today.slice(0, 7),
    days: days,
    absences: absences
  };
}

/**
 * Everything the Leave Settings dialog needs in one round trip: the rules, the holiday list,
 * the approvers and the leave types an accrual rule can apply to.
 */
function getSettings() {
  const ctx = loadContext_();
  const settings = readSettings_();
  settings.workingDays = settings.workingDays.slice();
  const typeNames = missingSheets_(ctx.spreadsheet).length ? [] : readLeaveTypes_(ctx).filter(type => type.active).map(type => type.name);
  return Object.assign({}, settings, {
    approvers: readApprovers_(),
    holidays: listHolidays_(ctx),
    holidaysSheetExists: Boolean(ctx.spreadsheet.getSheetByName(CONFIG.HOLIDAYS_SHEET)),
    leaveTypes: typeNames,
    workingWeekLabel: workingWeekLabel_(settings.workingDays)
  });
}

/**
 * Saves the settings (document properties, shared by everyone using this spreadsheet), the
 * approver list, and recalculates balances and the team calendar.
 * @param {Object} input working days, leave year, accrual rule, flags and `approvers` (text)
 */
function saveSettings(input) {
  const settings = validateSettings_(input);
  const approvers = input && input.approvers !== undefined ? parseApprovers_(input.approvers) : null;
  const recalculated = withDocumentLock_(() => {
    const properties = PropertiesService.getDocumentProperties();
    properties.setProperty(CONFIG.SETTINGS_KEY, JSON.stringify(settings));
    if (approvers) properties.setProperty(CONFIG.APPROVERS_PROP, approvers.join(','));
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (missingSheets_(spreadsheet).length) return false;
    refreshCalculatedSheets_(loadContext_(spreadsheet));
    return true;
  });
  return {
    settings: settings,
    approvers: readApprovers_(),
    message: recalculated ? 'Settings saved. Leave balances and the team calendar were recalculated.' : 'Settings saved.'
  };
}

/**
 * Recalculates the Leave Balances and Team Calendar sheets from the Leave Requests sheet
 * (menu command), e.g. after editing requests, employees or holidays by hand.
 */
function recalculateBalances() {
  const ui = SpreadsheetApp.getUi();
  try {
    const result = withDocumentLock_(() => refreshCalculatedSheets_(loadContext_()));
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `Leave balances recalculated for leave year ${result.year} and the team calendar updated.`, 'LeaveFlow', 6);
    return result;
  } catch (error) {
    ui.alert('Recalculate Balances', error.message, ui.ButtonSet.OK);
    return { success: false, error: error.message };
  }
}

/**
 * Writes the Leave Report sheet for the current leave year (menu command).
 */
function generateReports() {
  const ui = SpreadsheetApp.getUi();
  try {
    const result = withDocumentLock_(() => buildLeaveReport_(loadContext_()));
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `The leave report for leave year ${result.year} is on the "${CONFIG.REPORT_SHEET}" sheet.`, 'LeaveFlow', 8);
    return result;
  } catch (error) {
    ui.alert('Leave Reports', error.message, ui.ButtonSet.OK);
    return { success: false, error: error.message };
  }
}

/**
 * Helper function to include HTML files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ---------------------------------------------------------------------------
// Validation and planning
// ---------------------------------------------------------------------------

/**
 * Validates a request from the form and works out its days and balance impact.
 * Throws an Error with a message for the user when something is wrong.
 */
function planRequest_(input, ctx, data) {
  input = input || {};
  const employee = findEmployee_(data.employees, input.employeeId);
  if (!employee.active) {
    throw new Error(`${employee.name} is not an active employee (Employment Status: ${employee.status}).`);
  }
  const typeName = cleanText_(input.leaveType);
  if (!typeName) throw new Error('Please choose a leave type.');
  const leaveType = data.leaveTypes.find(type => sameText_(type.name, typeName));
  if (!leaveType) throw new Error(`The leave type "${typeName}" is not in the Leave Types sheet.`);
  if (!leaveType.active) throw new Error(`${leaveType.name} is not active (see the Leave Types sheet).`);

  const startDate = parseDateKey_(input.startDate);
  if (!startDate) throw new Error('Please enter a valid start date.');
  const endDate = parseDateKey_(input.endDate);
  if (!endDate) throw new Error('Please enter a valid end date.');
  if (endDate < startDate) throw new Error('The end date is before the start date.');
  if (dayDiff_(startDate, endDate) >= CONFIG.MAX_REQUEST_DAYS) {
    throw new Error(`A leave request can cover at most ${CONFIG.MAX_REQUEST_DAYS} days. Split longer leave into several requests.`);
  }
  const halfDay = input.halfDay === true || input.halfDay === 'true' || input.halfDay === 'on';
  if (halfDay && startDate !== endDate) throw new Error('A half day must start and end on the same date.');

  const workingDays = countLeaveDays_(startDate, endDate, ctx);
  if (!workingDays) {
    throw new Error('The selected dates contain no working days (weekends and holidays are not counted).');
  }
  const days = halfDay ? 0.5 : workingDays;

  const employeeRequests = data.requests.filter(request => sameText_(request.employeeId, employee.id));
  const clash = employeeRequests.find(request =>
    (request.status === STATUS.PENDING || request.status === STATUS.APPROVED) && hasValidRange_(request) &&
    request.startDate <= endDate && request.endDate >= startDate);
  if (clash) {
    throw new Error(`${employee.name} already has ${clash.status.toLowerCase()} leave on ${formatRange_(clash.startDate, clash.endDate)} (${clash.id}).`);
  }

  const balanceParts = [];
  let shortBy = 0;
  leaveYearsBetween_(startDate, endDate, ctx.settings).forEach(year => {
    const balance = balanceFor_(employee, leaveType, year, employeeRequests, ctx);
    if (balance.available === null) return;
    const needed = halfDay ? 0.5 : countLeaveDays_(maxKey_(startDate, year.start), minKey_(endDate, year.end), ctx);
    const after = round2_(balance.available - needed);
    if (after < 0) {
      if (ctx.settings.blockInsufficientBalance) {
        throw new Error(`Not enough ${leaveType.name}: ${employee.name} has ${fmtDays_(Math.max(balance.available, 0))} left in leave year ${year.label}, and this request needs ${fmtDays_(needed)}.`);
      }
      shortBy = round2_(shortBy - after);
    }
    balanceParts.push(`${after} of ${fmtDays_(balance.entitlement)} left after this request (leave year ${year.label})`);
  });

  const reason = cleanText_(input.reason).slice(0, CONFIG.MAX_TEXT_LENGTH);
  return {
    employee: employee,
    leaveType: leaveType,
    startDate: startDate,
    endDate: endDate,
    halfDay: halfDay,
    days: days,
    reason: reason,
    shortBy: shortBy,
    balanceText: balanceParts.length ? `${leaveType.name}: ${balanceParts.join('; ')}.` : `${leaveType.name} has no yearly limit.`
  };
}

function normalizeDecision_(status) {
  const text = cleanText_(status).toLowerCase();
  if (text === 'approved' || text === 'approve') return STATUS.APPROVED;
  if (text === 'rejected' || text === 'reject') return STATUS.REJECTED;
  throw new Error('The decision must be Approved or Rejected.');
}

function findEmployee_(employees, employeeId) {
  const id = cleanText_(employeeId);
  if (!id) throw new Error('Please choose an employee.');
  const employee = employees.find(item => sameText_(item.id, id));
  if (!employee) throw new Error(`Employee "${id}" is not in the Employees sheet.`);
  return employee;
}

function findRequest_(requests, requestId) {
  const id = cleanText_(requestId);
  if (!id) throw new Error('No request was chosen.');
  const matches = requests.filter(request => sameText_(request.id, id));
  if (!matches.length) throw new Error(`Request ${id} is not in the Leave Requests sheet.`);
  if (matches.length > 1) {
    throw new Error(`${matches.length} rows of the Leave Requests sheet have the ID ${id}. Give each request its own ID and try again.`);
  }
  return matches[0];
}

/**
 * Next request ID (LR0001, LR0002, ...): one more than the highest ID ever used, so IDs are
 * never reused even after rows are deleted. Call inside the document lock.
 */
function nextRequestId_(requests) {
  const properties = PropertiesService.getDocumentProperties();
  let highest = Number(properties.getProperty(CONFIG.LAST_REQUEST_NUMBER_KEY)) || 0;
  requests.forEach(request => {
    const match = /^LR(\d+)$/i.exec(request.id);
    if (match) highest = Math.max(highest, Number(match[1]));
  });
  const next = highest + 1;
  properties.setProperty(CONFIG.LAST_REQUEST_NUMBER_KEY, String(next));
  return `LR${String(next).padStart(4, '0')}`;
}

// ---------------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------------

function readSettings_() {
  const properties = PropertiesService.getDocumentProperties();
  let stored = {};
  const raw = properties.getProperty(CONFIG.SETTINGS_KEY);
  if (raw) {
    try {
      stored = JSON.parse(raw) || {};
    } catch (error) {
      stored = {};
    }
  } else {
    stored = legacySettings_(properties);
  }
  try {
    return validateSettings_(Object.assign({}, DEFAULT_SETTINGS, stored));
  } catch (error) {
    return validateSettings_(DEFAULT_SETTINGS);
  }
}

/**
 * The owner's August 2026 version kept the working week and the accrual rule in two document
 * properties of their own. They are read until the settings are saved once.
 */
function legacySettings_(properties) {
  const legacy = {};
  const week = String(properties.getProperty(CONFIG.WORKING_WEEK_PROP) || '').split(',').map(item => item.trim()).filter(Boolean).map(Number);
  const days = week.filter(day => Math.floor(day) === day && day >= 0 && day <= 6);
  if (days.length) legacy.workingDays = days;
  try {
    const policy = JSON.parse(properties.getProperty(CONFIG.ACCRUAL_PROP) || 'null');
    if (policy && typeof policy === 'object') {
      legacy.accrual = {
        leaveType: policy.leaveType,
        frequency: policy.frequency,
        rate: policy.rate,
        maxBalance: policy.maxBalance,
        carryOverCap: policy.carryOverCap
      };
      if (policy.leaveYearStartMonth) legacy.leaveYearStartMonth = policy.leaveYearStartMonth;
      if (policy.leaveYearStartDay) legacy.leaveYearStartDay = policy.leaveYearStartDay;
    }
  } catch (error) {
    // an unreadable legacy rule is ignored
  }
  return legacy;
}

function validateSettings_(input) {
  input = input || {};
  const days = Array.isArray(input.workingDays) ? input.workingDays : [];
  const workingDays = [];
  days.forEach(day => {
    const number = Number(day);
    if (Math.floor(number) === number && number >= 0 && number <= 6 && workingDays.indexOf(number) === -1) workingDays.push(number);
  });
  workingDays.sort((a, b) => a - b);
  if (!workingDays.length) throw new Error('Choose at least one working day.');
  const month = Number(input.leaveYearStartMonth);
  if (!(Math.floor(month) === month && month >= 1 && month <= 12)) throw new Error('Choose the month in which the leave year starts.');
  const day = input.leaveYearStartDay === undefined || input.leaveYearStartDay === '' ? 1 : Number(input.leaveYearStartDay);
  if (!(Math.floor(day) === day && day >= 1 && day <= 31)) throw new Error('The leave year start day must be between 1 and 31.');
  return {
    workingDays: workingDays,
    leaveYearStartMonth: month,
    leaveYearStartDay: day,
    accrual: validateAccrual_(input.accrual),
    prorateNewStarters: toBoolean_(input.prorateNewStarters),
    blockInsufficientBalance: toBoolean_(input.blockInsufficientBalance),
    notifyManagers: toBoolean_(input.notifyManagers),
    notifyEmployees: toBoolean_(input.notifyEmployees)
  };
}

/** Validates the accrual rule. A rate of 0 (or blank) means no rule is configured. */
function validateAccrual_(input) {
  input = input || {};
  const blank = value => value === '' || value === undefined || value === null;
  const rate = blank(input.rate) ? 0 : Number(input.rate);
  if (!isFinite(rate) || rate < 0 || rate > 366) throw new Error('Enter the accrual rate as a number of days from 0 to 366 (0 turns accrual off).');
  const frequency = String(input.frequency || '').toLowerCase() === 'annual' ? 'annual' : 'monthly';
  const carryOverCap = blank(input.carryOverCap) ? 0 : Number(input.carryOverCap);
  if (!isFinite(carryOverCap) || carryOverCap < 0) throw new Error('The carry-over cap must be zero or more days (zero means nothing carries over).');
  const maxBalance = blank(input.maxBalance) ? null : Number(input.maxBalance);
  if (maxBalance !== null && (!isFinite(maxBalance) || maxBalance <= 0)) throw new Error('The maximum balance must be greater than zero, or left blank for no maximum.');
  return {
    leaveType: cleanText_(input.leaveType) || CONFIG.ANNUAL_LEAVE_TYPE,
    frequency: frequency,
    rate: rate,
    maxBalance: maxBalance,
    carryOverCap: carryOverCap
  };
}

function workingWeekLabel_(days) {
  return days.map(day => WEEKDAY_NAMES[day].slice(0, 3)).join(', ');
}

// ---------------------------------------------------------------------------
// Approvers
// ---------------------------------------------------------------------------

/** The approver addresses (lower case), or an empty list when none are configured. */
function readApprovers_() {
  return String(PropertiesService.getDocumentProperties().getProperty(CONFIG.APPROVERS_PROP) || '')
    .split(',')
    .map(entry => entry.trim().toLowerCase())
    .filter(Boolean);
}

/** Valid, de-duplicated addresses from comma, semicolon or space separated text. */
function parseApprovers_(text) {
  const list = Array.isArray(text) ? text : String(text === undefined || text === null ? '' : text).split(/[,;\s]+/);
  const seen = {};
  const approvers = [];
  list.map(entry => cleanText_(entry).toLowerCase()).forEach(entry => {
    if (!/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(entry) || seen[entry]) return;
    seen[entry] = true;
    approvers.push(entry);
  });
  return approvers;
}

/**
 * Menu command: edits the approver list. Only people on the list may approve or reject
 * requests; with an empty list only the manager named on each request may decide it.
 */
function manageApprovers() {
  const ui = SpreadsheetApp.getUi();
  const current = readApprovers_();
  const response = ui.prompt(
    'LeaveFlow Approvers',
    'Comma-separated email addresses allowed to approve or reject requests.\n' +
    'Leave blank to fall back to each request\'s Manager Email.\n\n' +
    'Current: ' + (current.length ? current.join(', ') : '(none set)'),
    ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const approvers = parseApprovers_(response.getResponseText());
  withDocumentLock_(() => PropertiesService.getDocumentProperties().setProperty(CONFIG.APPROVERS_PROP, approvers.join(',')));
  ui.alert('Approvers Updated',
    approvers.length ? 'Approvers: ' + approvers.join(', ') : 'Approver list cleared. Each request\'s Manager Email will be used instead.',
    ui.ButtonSet.OK);
}

/**
 * Whether a user may approve or reject a request: never their own, and only people on the
 * approver list (or, with no list, the manager named on the request).
 */
function canApprove_(userEmail, request, approvers) {
  const user = cleanText_(userEmail).toLowerCase();
  if (!user) return { allowed: false, reason: 'LeaveFlow could not identify you, so the decision was not recorded.' };
  const employeeEmail = cleanText_(request.employeeEmail).toLowerCase();
  if (employeeEmail && employeeEmail === user) return { allowed: false, reason: 'You cannot approve or reject your own leave request.' };
  if (approvers.length) {
    return approvers.indexOf(user) !== -1
      ? { allowed: true, reason: '' }
      : { allowed: false, reason: 'You are not on the LeaveFlow approver list. Ask an administrator to add you under Extensions > LeaveFlow > Manage Approvers.' };
  }
  const manager = cleanText_(request.managerEmail).toLowerCase();
  if (!manager) return { allowed: false, reason: 'No approver list is configured and this request has no manager email, so nobody is authorised to decide it.' };
  return manager === user ? { allowed: true, reason: '' } : { allowed: false, reason: `Only ${request.managerEmail} can decide this request.` };
}

/** Whether a user may cancel a request: its employee, an approver or its manager. */
function canCancel_(userEmail, request, approvers) {
  const user = cleanText_(userEmail).toLowerCase();
  if (!user) return { allowed: false, reason: 'LeaveFlow could not identify you, so the cancellation was not recorded.' };
  const manager = cleanText_(request.managerEmail).toLowerCase();
  const employeeEmail = cleanText_(request.employeeEmail).toLowerCase();
  if (employeeEmail === user || manager === user || approvers.indexOf(user) !== -1) return { allowed: true, reason: '' };
  if (!approvers.length && !manager && !employeeEmail) return { allowed: true, reason: '' };
  return { allowed: false, reason: 'Only the employee, their manager or an approver can cancel this request.' };
}

// ---------------------------------------------------------------------------
// Reading the sheets
// ---------------------------------------------------------------------------

function loadContext_(spreadsheet) {
  const ss = spreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  const timeZone = ss.getSpreadsheetTimeZone();
  return {
    spreadsheet: ss,
    timeZone: timeZone,
    settings: readSettings_(),
    holidays: readHolidays_(ss, timeZone),
    today: Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd'),
    dateCache: {}
  };
}

function loadData_(ctx) {
  const requests = readRequests_(ctx);
  return {
    employees: readEmployees_(ctx),
    leaveTypes: readLeaveTypes_(ctx),
    requests: requests.list,
    requestsTable: requests.table
  };
}

function missingSheets_(spreadsheet) {
  return [CONFIG.EMPLOYEES_SHEET, CONFIG.LEAVE_TYPES_SHEET, CONFIG.LEAVE_REQUESTS_SHEET]
    .filter(name => !spreadsheet.getSheetByName(name));
}

/**
 * Reads a sheet as a table addressed by header names, so columns can be moved or added.
 */
function readTable_(spreadsheet, sheetName, requiredHeaders) {
  const sheet = spreadsheet.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`The "${sheetName}" sheet was not found. Choose Extensions > LeaveFlow > Setup Leave System first.`);
  }
  const values = sheet.getDataRange().getValues();
  const headers = (values[0] || []).map(header => String(header).trim());
  const column = {};
  headers.forEach((header, index) => {
    if (header && column[header] === undefined) column[header] = index;
  });
  const missing = requiredHeaders.filter(header => column[header] === undefined);
  if (missing.length) {
    throw new Error(`The "${sheetName}" sheet has no ${missing.map(header => `"${header}"`).join(', ')} column. Restore the header row (row 1) and try again.`);
  }
  return {
    sheet: sheet,
    headers: headers,
    column: column,
    rows: values.slice(1),
    cell: (row, header) => (column[header] === undefined ? '' : row[column[header]])
  };
}

function readEmployees_(ctx) {
  const table = readTable_(ctx.spreadsheet, CONFIG.EMPLOYEES_SHEET, ['Employee ID', 'First Name', 'Last Name']);
  const employees = [];
  table.rows.forEach(row => {
    const id = cleanText_(table.cell(row, 'Employee ID'));
    if (!id) return;
    const firstName = cleanText_(table.cell(row, 'First Name'));
    const lastName = cleanText_(table.cell(row, 'Last Name'));
    const status = cleanText_(table.cell(row, 'Employment Status'));
    employees.push({
      id: id,
      name: [firstName, lastName].filter(Boolean).join(' ') || id,
      email: cleanText_(table.cell(row, 'Email')),
      department: cleanText_(table.cell(row, 'Department')),
      managerEmail: cleanText_(table.cell(row, 'Manager Email')),
      startDate: toDateKey_(table.cell(row, 'Start Date'), ctx.timeZone),
      status: status,
      active: !status || status.toLowerCase() === 'active',
      annualEntitlement: toNumberOrNull_(table.cell(row, 'Annual Leave Entitlement'))
    });
  });
  return employees;
}

function readLeaveTypes_(ctx) {
  const table = readTable_(ctx.spreadsheet, CONFIG.LEAVE_TYPES_SHEET, ['Leave Type']);
  return table.rows
    .map(row => ({
      name: cleanText_(table.cell(row, 'Leave Type')),
      description: cleanText_(table.cell(row, 'Description')),
      maxDays: toNumberOrNull_(table.cell(row, 'Max Days Per Year')),
      requiresApproval: !isNo_(table.cell(row, 'Requires Approval')),
      active: !isNo_(table.cell(row, 'Active'))
    }))
    .filter(type => type.name);
}

function readRequests_(ctx) {
  const table = readTable_(ctx.spreadsheet, CONFIG.LEAVE_REQUESTS_SHEET, REQUIRED_REQUEST_COLUMNS);
  const list = [];
  table.rows.forEach((row, index) => {
    const id = cleanText_(table.cell(row, 'Request ID'));
    if (!id) return;
    list.push({
      rowNumber: index + 2,
      id: id,
      employeeId: cleanText_(table.cell(row, 'Employee ID')),
      employeeName: cleanText_(table.cell(row, 'Employee Name')),
      leaveType: cleanText_(table.cell(row, 'Leave Type')),
      startDate: toDateKey_(table.cell(row, 'Start Date'), ctx.timeZone),
      endDate: toDateKey_(table.cell(row, 'End Date'), ctx.timeZone),
      storedDays: toNumberOrNull_(table.cell(row, 'Days Requested')),
      reason: cleanText_(table.cell(row, 'Reason')),
      status: normalizeStatus_(table.cell(row, 'Status')),
      managerEmail: cleanText_(table.cell(row, 'Manager Email')),
      submittedText: toDateTimeText_(table.cell(row, 'Submitted Date'), ctx.timeZone),
      decidedText: toDateTimeText_(table.cell(row, 'Approved Date'), ctx.timeZone),
      decidedBy: cleanText_(table.cell(row, 'Approved By')),
      comments: cleanText_(table.cell(row, 'Comments'))
    });
  });
  return { table: table, list: list };
}

/** Column positions of the Holidays sheet, by header (version 1.0 sheets call the name column "Holiday"). */
function holidayColumns_(headers) {
  const lower = headers.map(header => cleanText_(header).toLowerCase());
  const find = names => {
    for (let i = 0; i < names.length; i++) {
      const index = lower.indexOf(names[i]);
      if (index >= 0) return index;
    }
    return -1;
  };
  const date = find(['date']);
  const name = find(['holiday name', 'holiday', 'name']);
  return {
    date: date >= 0 ? date : 0,
    name: name >= 0 ? name : (date === 1 ? 0 : 1),
    repeats: find(['repeats every year', 'repeats annually', 'repeats'])
  };
}

/** Every holiday of the Holidays sheet (optional sheet): { date, name, repeats, row }. */
function parseHolidays_(spreadsheet, timeZone) {
  const sheet = spreadsheet.getSheetByName(CONFIG.HOLIDAYS_SHEET);
  const list = [];
  if (!sheet || sheet.getLastRow() < 2) return list;
  const values = sheet.getDataRange().getValues();
  const cols = holidayColumns_(values[0]);
  for (let i = 1; i < values.length; i++) {
    const key = toDateKey_(values[i][cols.date], timeZone);
    if (!key) continue;
    list.push({
      date: key,
      name: cleanText_(values[i][cols.name]) || 'Holiday',
      repeats: cols.repeats >= 0 && isYes_(values[i][cols.repeats]),
      row: i + 1
    });
  }
  return list;
}

/** Holiday lookups: dates that are never counted as leave days, and dates that repeat every year. */
function readHolidays_(spreadsheet, timeZone) {
  const holidays = { byDate: {}, byMonthDay: {}, count: 0 };
  parseHolidays_(spreadsheet, timeZone).forEach(holiday => {
    if (holiday.repeats) holidays.byMonthDay[holiday.date.slice(5)] = holiday.name;
    else holidays.byDate[holiday.date] = holiday.name;
    holidays.count++;
  });
  return holidays;
}

/** The name of the holiday on a date, or '' when it is not one. */
function holidayName_(key, ctx) {
  return ctx.holidays.byDate[key] || ctx.holidays.byMonthDay[key.slice(5)] || '';
}

function isYes_(value) {
  return value === true || /^(yes|y|true|1)$/i.test(cleanText_(value));
}

/** Holidays for the settings dialog, sorted by date. */
function listHolidays_(ctx) {
  return parseHolidays_(ctx.spreadsheet, ctx.timeZone)
    .sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.name.localeCompare(b.name)))
    .map(holiday => ({ date: holiday.date, name: holiday.name, repeats: holiday.repeats }));
}

/**
 * Adds a public holiday to the Holidays sheet (created when missing). Leave days are never
 * counted on holidays; a holiday that repeats every year applies to the same date each year.
 * @param {{date: string, name: string, repeatsAnnually: boolean}} input
 */
function addHoliday(input) {
  input = input || {};
  const date = parseDateKey_(input.date);
  if (!date) throw new Error('Enter a valid holiday date.');
  const name = cleanText_(input.name).slice(0, 100);
  if (!name) throw new Error('Enter a name for the holiday.');
  const repeats = input.repeatsAnnually === true || input.repeatsAnnually === 'true' || input.repeatsAnnually === 'on';
  return withDocumentLock_(() => {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const created = [];
    const ensured = ensureSheet_(spreadsheet, CONFIG.HOLIDAYS_SHEET, HEADERS.HOLIDAYS, created);
    const sheet = ensured.sheet;
    if (ensured.isNew) sheet.getRange(2, 1, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('yyyy-mm-dd');
    const ctx = loadContext_(spreadsheet);
    const existing = parseHolidays_(spreadsheet, ctx.timeZone);
    if (existing.some(holiday => holiday.date === date && sameText_(holiday.name, name))) {
      throw new Error(`${name} is already recorded on ${date}.`);
    }
    const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0].map(cleanText_);
    const cols = holidayColumns_(headers);
    if (cols.repeats < 0) {
      cols.repeats = headers.length;
      sheet.getRange(1, cols.repeats + 1).setValue('Repeats Every Year').setFontWeight('bold');
    }
    const width = Math.max(headers.length, cols.repeats + 1, cols.name + 1, cols.date + 1);
    const row = [];
    for (let i = 0; i < width; i++) row.push('');
    row[cols.date] = toSheetDate_(date, ctx);
    row[cols.name] = asText_(name);
    row[cols.repeats] = repeats ? 'Yes' : 'No';
    sheet.appendRow(row);
    sheet.getRange(sheet.getLastRow(), cols.date + 1).setNumberFormat('yyyy-mm-dd');
    refreshAfterHolidayChange_(spreadsheet);
    return { success: true, message: `Added ${name} on ${date}${repeats ? ' (repeats every year)' : ''}.`, holidays: listHolidays_(loadContext_(spreadsheet)) };
  });
}

/**
 * Removes a public holiday, matched on its date and (when given) its name.
 * @param {string} dateKey 'yyyy-MM-dd'
 * @param {string} name
 */
function removeHoliday(dateKey, name) {
  const target = cleanText_(dateKey);
  const wanted = cleanText_(name).toLowerCase();
  return withDocumentLock_(() => {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const ctx = loadContext_(spreadsheet);
    const match = parseHolidays_(spreadsheet, ctx.timeZone).find(holiday => holiday.date === target && (!wanted || holiday.name.toLowerCase() === wanted));
    if (!match) throw new Error(`No holiday matching ${target || '(no date)'} was found.`);
    const sheet = spreadsheet.getSheetByName(CONFIG.HOLIDAYS_SHEET);
    if (sheet.getMaxRows() > Math.max(sheet.getFrozenRows(), 1) + 1) sheet.deleteRow(match.row);
    else sheet.getRange(match.row, 1, 1, sheet.getMaxColumns()).clearContent();
    refreshAfterHolidayChange_(spreadsheet);
    return { success: true, message: `Removed ${match.name} on ${target}.`, holidays: listHolidays_(loadContext_(spreadsheet)) };
  });
}

/** Holidays change which days are working days, so the calendar and balances are recalculated. */
function refreshAfterHolidayChange_(spreadsheet) {
  if (!missingSheets_(spreadsheet).length) refreshCalculatedSheets_(loadContext_(spreadsheet));
}

function normalizeStatus_(value) {
  const text = cleanText_(value);
  const known = [STATUS.PENDING, STATUS.APPROVED, STATUS.REJECTED, STATUS.CANCELLED];
  const match = known.find(status => status.toLowerCase() === text.toLowerCase());
  if (match) return match;
  return text.toLowerCase() === 'canceled' ? STATUS.CANCELLED : text;
}

// ---------------------------------------------------------------------------
// Leave days, leave years and balances
// ---------------------------------------------------------------------------

function isWorkingDay_(key, ctx) {
  return ctx.settings.workingDays.indexOf(weekday_(key)) !== -1 && !holidayName_(key, ctx);
}

/** Working days from startKey to endKey inclusive (weekends and holidays are not counted). */
function countLeaveDays_(startKey, endKey, ctx) {
  let days = 0;
  let key = startKey;
  for (let i = 0; key <= endKey && i < 3660; i++) {
    if (isWorkingDay_(key, ctx)) days++;
    key = addDays_(key, 1);
  }
  return days;
}

function nextWorkingDay_(key, ctx) {
  let candidate = key;
  for (let i = 0; i < 14; i++) {
    if (isWorkingDay_(candidate, ctx)) return candidate;
    candidate = addDays_(candidate, 1);
  }
  return key;
}

function hasValidRange_(request) {
  return Boolean(request.startDate && request.endDate && request.endDate >= request.startDate);
}

function isHalfDay_(request) {
  return request.storedDays === 0.5 && request.startDate === request.endDate;
}

/** Days of a request: the stored Days Requested, or working days when it is blank. */
function requestDays_(request, ctx) {
  if (request.storedDays !== null && request.storedDays >= 0) return request.storedDays;
  return hasValidRange_(request) ? countLeaveDays_(request.startDate, request.endDate, ctx) : 0;
}

/** Days of a request that fall between two dates (inclusive), e.g. one leave year. */
function requestDaysBetween_(request, fromKey, toKey, ctx) {
  if (!hasValidRange_(request) || request.endDate < fromKey || request.startDate > toKey) return 0;
  if (request.startDate >= fromKey && request.endDate <= toKey) return requestDays_(request, ctx);
  return countLeaveDays_(maxKey_(request.startDate, fromKey), minKey_(request.endDate, toKey), ctx);
}

function currentLeaveYear_(ctx) {
  return leaveYearContaining_(ctx.today, ctx.settings);
}

function leaveYearContaining_(key, settings) {
  const year = Number(key.slice(0, 4));
  const start = dateKeyIn_(year, settings.leaveYearStartMonth, settings.leaveYearStartDay);
  return leaveYear_(key >= start ? year : year - 1, settings);
}

/** 'yyyy-MM-dd' for a month and day, with the day limited to the length of that month (31 February is 28 or 29). */
function dateKeyIn_(year, month, day) {
  const lastDay = new Date(Date.UTC(year, month, 0)).getUTCDate();
  return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(Math.min(day, lastDay)).padStart(2, '0')}`;
}

function leaveYear_(startYear, settings) {
  const start = dateKeyIn_(startYear, settings.leaveYearStartMonth, settings.leaveYearStartDay);
  const next = dateKeyIn_(startYear + 1, settings.leaveYearStartMonth, settings.leaveYearStartDay);
  const end = addDays_(next, -1);
  const calendarYear = settings.leaveYearStartMonth === 1 && settings.leaveYearStartDay === 1;
  const label = calendarYear ? String(startYear) : `${startYear}/${String(startYear + 1).slice(-2)}`;
  return {
    startYear: startYear,
    start: start,
    next: next,
    end: end,
    label: label,
    rangeText: `${formatKey_(start, 'd MMM yyyy')} - ${formatKey_(end, 'd MMM yyyy')}`
  };
}

function leaveYearsBetween_(startKey, endKey, settings) {
  const years = [];
  let year = leaveYearContaining_(startKey, settings);
  while (year.start <= endKey) {
    years.push(year);
    year = leaveYear_(year.startYear + 1, settings);
  }
  return years;
}

/**
 * Entitlement of an employee for a leave type in a leave year, or null for no limit.
 * Annual Leave uses the employee's Annual Leave Entitlement (falling back to the leave type's
 * Max Days Per Year) and is prorated for people who start during the leave year.
 */
function entitlementFor_(employee, leaveType, year, ctx) {
  const isAnnual = sameText_(leaveType.name, CONFIG.ANNUAL_LEAVE_TYPE);
  let entitlement = leaveType.maxDays;
  if (isAnnual && employee.annualEntitlement !== null) entitlement = employee.annualEntitlement;
  if (entitlement === null) return null;
  if (isAnnual && ctx.settings.prorateNewStarters && employee.startDate && employee.startDate > year.start) {
    if (employee.startDate > year.end) return 0;
    const yearDays = dayDiff_(year.start, year.end) + 1;
    const employedDays = dayDiff_(employee.startDate, year.end) + 1;
    return Math.round(entitlement * employedDays / yearDays * 2) / 2; // nearest half day
  }
  return entitlement;
}

/** Days of one leave type that an employee has taken (approved) or has pending in a leave year. */
function usedDays_(employeeRequests, leaveTypeName, year, ctx, employeeId) {
  let taken = 0;
  let pending = 0;
  employeeRequests.forEach(request => {
    if (!sameText_(request.employeeId, employeeId) || !sameText_(request.leaveType, leaveTypeName)) return;
    if (request.status === STATUS.APPROVED) taken += requestDaysBetween_(request, year.start, year.end, ctx);
    else if (request.status === STATUS.PENDING) pending += requestDaysBetween_(request, year.start, year.end, ctx);
  });
  return { taken: round2_(taken), pending: round2_(pending) };
}

/** Balance of one employee and leave type in a leave year: approved leave is taken. */
function balanceFor_(employee, leaveType, year, employeeRequests, ctx) {
  const rule = accrualRuleFor_(leaveType, ctx);
  const accrual = rule ? accrualEntitlement_(employee, leaveType, year, employeeRequests, ctx, rule, '', 0) : null;
  const entitlement = accrual ? accrual.entitlement : entitlementFor_(employee, leaveType, year, ctx);
  const used = usedDays_(employeeRequests, leaveType.name, year, ctx, employee.id);
  return {
    employeeId: employee.id,
    employeeName: employee.name,
    leaveType: leaveType.name,
    year: year.label,
    entitlement: entitlement,
    taken: used.taken,
    pending: used.pending,
    available: entitlement === null ? null : round2_(entitlement - used.taken - used.pending),
    accrual: accrual,
    accrualSkipped: Boolean(rule && !accrual)
  };
}

// ---------------------------------------------------------------------------
// Accrual and carry-over
// ---------------------------------------------------------------------------

/** The accrual rule when it applies to this leave type; nothing applies until a rate above 0 is saved. */
function accrualRuleFor_(leaveType, ctx) {
  const rule = ctx.settings.accrual;
  return rule && rule.rate > 0 && sameText_(rule.leaveType, leaveType.name) ? rule : null;
}

function accrualSummary_(rule) {
  return `${rule.rate} day${rule.rate === 1 ? '' : 's'} per ${rule.frequency === 'annual' ? 'leave year' : 'month'} of ${rule.leaveType}`;
}

/** Whole months from one day to another, never negative. */
function completedMonths_(fromKey, toKey) {
  const from = fromKey.split('-').map(Number);
  const to = toKey.split('-').map(Number);
  let months = (to[0] - from[0]) * 12 + (to[1] - from[1]);
  if (to[2] < from[2]) months--;
  return months > 0 ? months : 0;
}

/**
 * Days accrued in a leave year as of a date. A monthly rule credits the rate for each completed
 * month of service in the leave year; an annual rule credits the full rate to someone employed at
 * the start of the leave year and a share by completed months to someone who joined later. The
 * basis text says which calculation was used, so the figure can be checked.
 */
function accruedDays_(startKey, year, rule, asOfKey) {
  if (asOfKey < startKey) {
    return { accrued: 0, basis: `Employment starts on ${startKey}, after ${asOfKey}, so nothing has accrued yet.` };
  }
  const accrualStart = maxKey_(startKey, year.start);
  if (rule.frequency === 'annual') {
    const months = Math.min(completedMonths_(accrualStart, year.next), 12);
    return {
      accrued: round2_(rule.rate * months / 12),
      basis: `${rule.rate} day(s) per leave year x ${months}/12 month(s) of the leave year starting ${year.start}`
    };
  }
  const months = Math.min(completedMonths_(accrualStart, asOfKey), 12);
  return {
    accrued: round2_(rule.rate * months),
    basis: `${rule.rate} day(s) per month x ${months} completed month(s) since ${accrualStart}`
  };
}

/**
 * Entitlement of an employee under the accrual rule in a leave year: the days accrued as of
 * `asOfKey` (today, or the end of a past leave year) plus unused days carried over from the
 * previous leave year (at most the carry-over cap), never above the maximum balance. Days above
 * the cap or the maximum are forfeited. Everything is calculated from the requests, so there is
 * nothing to rewrite or lose. Returns null for an employee without a start date.
 */
function accrualEntitlement_(employee, leaveType, year, employeeRequests, ctx, rule, asOfKey, depth) {
  if (!employee.startDate) return null;
  const asOf = asOfKey || minKey_(ctx.today, year.next);
  const accrual = accruedDays_(employee.startDate, year, rule, asOf);
  let carriedOver = 0;
  let forfeited = 0;
  const previous = leaveYear_(year.startYear - 1, ctx.settings);
  if (employee.startDate <= previous.end && depth < 60) {
    const before = accrualEntitlement_(employee, leaveType, previous, employeeRequests, ctx, rule, previous.next, depth + 1);
    const used = usedDays_(employeeRequests, leaveType.name, previous, ctx, employee.id);
    const unused = Math.max(round2_(before.entitlement - used.taken - used.pending), 0);
    carriedOver = Math.min(unused, rule.carryOverCap);
    forfeited = round2_(unused - carriedOver);
  }
  let entitlement = round2_(accrual.accrued + carriedOver);
  let cappedByMaximum = false;
  if (rule.maxBalance !== null && entitlement > rule.maxBalance) {
    forfeited = round2_(forfeited + entitlement - rule.maxBalance);
    entitlement = rule.maxBalance;
    cappedByMaximum = true;
  }
  return {
    entitlement: entitlement,
    accrued: accrual.accrued,
    carriedOver: round2_(carriedOver),
    forfeited: forfeited,
    cappedByMaximum: cappedByMaximum,
    basis: accrual.basis + (carriedOver ? `, plus ${fmtDays_(carriedOver)} carried over` : '') + (cappedByMaximum ? `, capped at the ${rule.maxBalance}-day maximum balance` : '')
  };
}

/**
 * The days an employee has accrued (plus carry-over) as of a date, from their Start Date and the
 * accrual rule saved in Leave Settings, with the leave taken in that leave year.
 * @param {string} employeeId
 * @param {string} asOfDate 'yyyy-MM-dd'; blank for today
 */
function calculateAccruedEntitlement(employeeId, asOfDate) {
  const ctx = loadContext_();
  const rule = ctx.settings.accrual;
  if (!(rule.rate > 0)) {
    throw new Error('Leave accrual is not configured. Open LeaveFlow > Leave Settings and save an accrual rule first.');
  }
  const data = loadData_(ctx);
  const employee = findEmployee_(data.employees, employeeId);
  if (!employee.startDate) {
    throw new Error(`${employee.name} has no Start Date on the Employees sheet, so accrual cannot be calculated.`);
  }
  const asOf = cleanText_(asOfDate) ? parseDateKey_(asOfDate) : ctx.today;
  if (!asOf) throw new Error('Enter the date as YYYY-MM-DD.');
  const leaveType = data.leaveTypes.find(type => sameText_(type.name, rule.leaveType)) || { name: rule.leaveType };
  const year = leaveYearContaining_(asOf, ctx.settings);
  const requests = data.requests.filter(request => sameText_(request.employeeId, employee.id));
  const detail = accrualEntitlement_(employee, leaveType, year, requests, ctx, rule, asOf, 0);
  const used = usedDays_(requests, leaveType.name, year, ctx, employee.id);
  return {
    success: true,
    employeeId: employee.id,
    employeeName: employee.name,
    leaveType: leaveType.name,
    startDate: employee.startDate,
    asOf: asOf,
    leaveYearStart: year.start,
    leaveYearEnd: year.end,
    accruedDays: detail.accrued,
    carriedOverDays: detail.carriedOver,
    entitlementDays: detail.entitlement,
    takenDays: used.taken,
    pendingDays: used.pending,
    remainingDays: round2_(detail.entitlement - used.taken - used.pending),
    cappedByMaximum: detail.cappedByMaximum,
    basis: detail.basis,
    message: `${employee.name} has accrued ${fmtDays_(detail.accrued)} of ${leaveType.name} as of ${asOf}` +
      (detail.carriedOver ? `, with ${fmtDays_(detail.carriedOver)} carried over,` : '') +
      ` and has taken ${fmtDays_(used.taken)} (approved) in the leave year starting ${year.start}.`
  };
}

/**
 * Applies the accrual rule and the carry-over cap to the Leave Balances sheet for the current
 * leave year. Entitlements are calculated from the Start Date, the rule and the requests, so
 * applying it rewrites only the calculated Leave Balances sheet; no request or employee data is
 * touched. Returns what was carried over and what was forfeited.
 */
function applyAccrualAndCarryOver() {
  return withDocumentLock_(() => {
    const ctx = loadContext_();
    const rule = ctx.settings.accrual;
    if (!(rule.rate > 0)) {
      throw new Error('Leave accrual is not configured. Open LeaveFlow > Leave Settings and save an accrual rule first.');
    }
    if (missingSheets_(ctx.spreadsheet).length) {
      throw new Error('The LeaveFlow sheets do not exist yet. Choose Extensions > LeaveFlow > Setup Leave System first.');
    }
    const data = loadData_(ctx);
    const leaveType = data.leaveTypes.find(type => type.active && sameText_(type.name, rule.leaveType));
    if (!leaveType) {
      throw new Error(`The accrual rule is for "${rule.leaveType}", which is not an active leave type in the Leave Types sheet.`);
    }
    const year = currentLeaveYear_(ctx);
    let updated = 0;
    let carriedOver = 0;
    let forfeited = 0;
    const skipped = [];
    data.employees.filter(employee => employee.active).forEach(employee => {
      const requests = data.requests.filter(request => sameText_(request.employeeId, employee.id));
      const detail = accrualEntitlement_(employee, leaveType, year, requests, ctx, rule, '', 0);
      if (!detail) {
        skipped.push(`${employee.name} (no start date on the Employees sheet)`);
        return;
      }
      updated++;
      carriedOver = round2_(carriedOver + detail.carriedOver);
      forfeited = round2_(forfeited + detail.forfeited);
    });
    if (!updated) {
      throw new Error(`No ${leaveType.name} balance could be calculated${skipped.length ? `: ${skipped.join('; ')}` : '.'}`);
    }
    refreshCalculatedSheets_(ctx, data);
    const message = `${updated} ${leaveType.name} balance${updated === 1 ? '' : 's'} calculated for the leave year starting ${year.start}. ` +
      `${fmtDays_(carriedOver)} carried over within the ${rule.carryOverCap}-day cap; ${fmtDays_(forfeited)} forfeited above it` +
      `${rule.maxBalance === null ? '' : ` or above the ${rule.maxBalance}-day maximum balance`}.` +
      `${skipped.length ? ` Skipped: ${skipped.join('; ')}.` : ''}`;
    return { success: true, rowsUpdated: updated, carriedOverDays: carriedOver, forfeitedDays: forfeited, skipped: skipped, leaveYear: year.label, message: message };
  });
}

/** Menu command: applies the accrual rule and reports the outcome (or the reason it did not run). */
function applyAccrualAndCarryOverFromMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    const result = applyAccrualAndCarryOver();
    ui.alert('Apply Accrual and Carry-Over', result.message, ui.ButtonSet.OK);
    return result;
  } catch (error) {
    ui.alert('Apply Accrual and Carry-Over', error.message, ui.ButtonSet.OK);
    return { success: false, error: error.message };
  }
}

function computeBalances_(ctx, data, year) {
  const byEmployee = {};
  data.requests.forEach(request => {
    const key = request.employeeId.toLowerCase();
    (byEmployee[key] = byEmployee[key] || []).push(request);
  });
  const balances = [];
  data.employees.filter(employee => employee.active).forEach(employee => {
    const requests = byEmployee[employee.id.toLowerCase()] || [];
    data.leaveTypes.filter(type => type.active).forEach(type => {
      balances.push(balanceFor_(employee, type, year, requests, ctx));
    });
  });
  return balances;
}

// ---------------------------------------------------------------------------
// Writing the calculated sheets
// ---------------------------------------------------------------------------

/** Rewrites Leave Balances and Team Calendar from the requests. Call inside the document lock. */
function refreshCalculatedSheets_(ctx, data) {
  const current = data || loadData_(ctx);
  const year = currentLeaveYear_(ctx);
  const balances = computeBalances_(ctx, current, year);
  writeBalances_(ctx, balances);
  const calendarRows = writeTeamCalendar_(ctx, current);
  return { success: true, year: year.label, balances: balances.length, calendarRows: calendarRows };
}

function getCalculatedSheet_(spreadsheet, name, headers) {
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
    writeHeaderRow_(sheet, headers);
    protectCalculatedSheet_(sheet);
  }
  return sheet;
}

/** Replaces everything below the header row with new rows (one batch write). */
function replaceTableBody_(sheet, headers, rows) {
  const lastRow = sheet.getLastRow();
  const lastColumn = Math.max(sheet.getLastColumn(), headers.length);
  if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, lastColumn).clearContent();
  writeHeaderRow_(sheet, headers);
  if (rows.length) sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
}

function writeBalances_(ctx, balances) {
  const sheet = getCalculatedSheet_(ctx.spreadsheet, CONFIG.LEAVE_BALANCES_SHEET, HEADERS.BALANCES);
  const now = new Date();
  const rows = balances.map(balance => [
    asText_(balance.employeeId),
    asText_(balance.employeeName),
    asText_(balance.leaveType),
    asText_(balance.year),
    balance.entitlement === null ? 'No limit' : balance.entitlement,
    balance.taken,
    balance.pending,
    balance.available === null ? 'No limit' : balance.available,
    now
  ]);
  replaceTableBody_(sheet, HEADERS.BALANCES, rows);
  if (rows.length) sheet.getRange(2, HEADERS.BALANCES.length, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
}

/** One row per working day of approved leave, sorted by date. Returns the number of rows. */
function writeTeamCalendar_(ctx, data) {
  const entries = [];
  data.requests.forEach(request => {
    if (request.status !== STATUS.APPROVED || !hasValidRange_(request)) return;
    const halfDay = isHalfDay_(request);
    const name = request.employeeName || request.employeeId;
    let key = request.startDate;
    for (let i = 0; key <= request.endDate && i < CONFIG.MAX_REQUEST_DAYS; i++) {
      if (halfDay || isWorkingDay_(key, ctx)) {
        entries.push({ key: key, name: name, leaveType: request.leaveType + (halfDay ? ' (half day)' : '') });
      }
      key = addDays_(key, 1);
    }
  });
  entries.sort((a, b) => (a.key < b.key ? -1 : a.key > b.key ? 1 : a.name.localeCompare(b.name)));
  const sheet = getCalculatedSheet_(ctx.spreadsheet, CONFIG.CALENDAR_SHEET, HEADERS.CALENDAR);
  const rows = entries.map(entry => [toSheetDate_(entry.key, ctx), asText_(entry.name), asText_(entry.leaveType), STATUS.APPROVED]);
  replaceTableBody_(sheet, HEADERS.CALENDAR, rows);
  if (rows.length) sheet.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  return rows.length;
}

/** Appends a row to a table by header names. Returns the new row number. */
function appendRecord_(table, values) {
  const row = table.headers.map(header => (values[header] === undefined ? '' : values[header]));
  table.sheet.appendRow(row);
  const rowNumber = table.sheet.getLastRow();
  formatDateCells_(table, rowNumber, values);
  return rowNumber;
}

/** Writes some cells of one table row, addressed by header names. */
function setRequestCells_(table, rowNumber, values) {
  Object.keys(values).forEach(header => {
    if (table.column[header] === undefined) return;
    table.sheet.getRange(rowNumber, table.column[header] + 1).setValue(values[header]);
  });
  formatDateCells_(table, rowNumber, values);
}

function formatDateCells_(table, rowNumber, values) {
  const formats = { 'Start Date': 'yyyy-mm-dd', 'End Date': 'yyyy-mm-dd', 'Submitted Date': 'yyyy-mm-dd hh:mm', 'Approved Date': 'yyyy-mm-dd hh:mm' };
  Object.keys(formats).forEach(header => {
    if (table.column[header] === undefined || !isDate_(values[header])) return;
    table.sheet.getRange(rowNumber, table.column[header] + 1).setNumberFormat(formats[header]);
  });
}

// ---------------------------------------------------------------------------
// Report
// ---------------------------------------------------------------------------

/** Writes the Leave Report sheet: days taken by employee, by month and by department. */
function buildLeaveReport_(ctx) {
  const data = loadData_(ctx);
  refreshCalculatedSheets_(ctx, data);
  const year = currentLeaveYear_(ctx);
  const counted = data.requests.filter(request =>
    (request.status === STATUS.APPROVED || request.status === STATUS.PENDING) &&
    requestDaysBetween_(request, year.start, year.end, ctx) > 0);

  const typeNames = data.leaveTypes.filter(type => type.active).map(type => type.name);
  counted.forEach(request => {
    if (request.leaveType && !typeNames.some(name => sameText_(name, request.leaveType))) typeNames.push(request.leaveType);
  });
  const typeIndex = name => typeNames.findIndex(item => sameText_(item, name));
  const annualType = data.leaveTypes.find(type => type.active && sameText_(type.name, CONFIG.ANNUAL_LEAVE_TYPE));

  // People: active employees, plus anyone with leave this year (e.g. people who have left).
  const people = data.employees.filter(employee => employee.active || counted.some(request => sameText_(request.employeeId, employee.id)));
  counted.forEach(request => {
    if (!people.some(person => sameText_(person.id, request.employeeId))) {
      people.push({ id: request.employeeId, name: request.employeeName || request.employeeId, department: '', active: false, startDate: '', annualEntitlement: null });
    }
  });

  const employeeRows = people.map(person => {
    const taken = typeNames.map(() => 0);
    let pending = 0;
    counted.forEach(request => {
      if (!sameText_(request.employeeId, person.id)) return;
      const days = requestDaysBetween_(request, year.start, year.end, ctx);
      if (request.status === STATUS.APPROVED) taken[typeIndex(request.leaveType)] += days;
      else pending += days;
    });
    const total = taken.reduce((sum, days) => sum + days, 0);
    let annualLeft = '';
    if (annualType && person.active) {
      const balance = balanceFor_(person, annualType, year, counted, ctx);
      annualLeft = balance.available === null ? 'No limit' : balance.available;
    }
    return [asText_(person.id), asText_(person.name), asText_(person.department)]
      .concat(taken.map(round2_), [round2_(total), round2_(pending), annualLeft]);
  });

  const monthRows = [];
  let monthKey = year.start.slice(0, 7);
  for (let i = 0; i < 12; i++) {
    const from = `${monthKey}-01`;
    const to = addDays_(`${addMonths_(monthKey, 1)}-01`, -1);
    const days = typeNames.map(() => 0);
    counted.forEach(request => {
      if (request.status === STATUS.APPROVED) days[typeIndex(request.leaveType)] += requestDaysBetween_(request, from, to, ctx);
    });
    monthRows.push([formatKey_(from, 'MMM yyyy')].concat(days.map(round2_), [round2_(days.reduce((sum, value) => sum + value, 0))]));
    monthKey = addMonths_(monthKey, 1);
  }

  const departments = {};
  people.forEach((person, index) => {
    const name = person.department || '(No department)';
    const entry = departments[name] = departments[name] || { employees: 0, taken: 0 };
    if (person.active) entry.employees++;
    entry.taken += employeeRows[index][3 + typeNames.length];
  });
  const departmentRows = Object.keys(departments).sort().map(name => {
    const entry = departments[name];
    return [asText_(name), entry.employees, round2_(entry.taken), entry.employees ? round2_(entry.taken / entry.employees) : ''];
  });

  const annualHeader = annualType ? `${annualType.name} left` : 'Annual leave left';
  const blocks = [
    { title: 'Days taken by employee (approved leave)', headers: ['Employee ID', 'Employee', 'Department'].concat(typeNames, ['Total taken', 'Pending', annualHeader]), rows: employeeRows },
    { title: 'Days taken by month (approved leave)', headers: ['Month'].concat(typeNames, ['Total']), rows: monthRows },
    { title: 'By department', headers: ['Department', 'Active employees', 'Days taken', 'Days per employee'], rows: departmentRows }
  ];

  let sheet = ctx.spreadsheet.getSheetByName(CONFIG.REPORT_SHEET);
  if (!sheet) {
    sheet = ctx.spreadsheet.insertSheet(CONFIG.REPORT_SHEET);
  } else if (sheet.getLastRow() > 0 && String(sheet.getRange(1, 1).getValue()).indexOf('Leave report: ') !== 0) {
    // Never clear a sheet of that name that LeaveFlow did not write.
    throw new Error(`A sheet named "${CONFIG.REPORT_SHEET}" already exists and was not written by LeaveFlow, so it was left alone. Rename that sheet and run the report again.`);
  }
  sheet.clear();
  sheet.getRange(1, 1).setValue(`Leave report: leave year ${year.label} (${year.rangeText})`).setFontWeight('bold').setFontSize(14);
  sheet.getRange(2, 1).setValue(`Generated ${Utilities.formatDate(new Date(), ctx.timeZone, 'yyyy-MM-dd HH:mm')} (${ctx.timeZone}). Days are working days; weekends and holidays are not counted.`);
  let row = 4;
  let widest = 1;
  blocks.forEach(block => {
    sheet.getRange(row, 1).setValue(block.title).setFontWeight('bold');
    sheet.getRange(row + 1, 1, 1, block.headers.length).setValues([block.headers]).setFontWeight('bold').setBackground('#e8f6f8');
    if (block.rows.length) sheet.getRange(row + 2, 1, block.rows.length, block.headers.length).setValues(block.rows);
    else sheet.getRange(row + 2, 1).setValue('No data');
    widest = Math.max(widest, block.headers.length);
    row += Math.max(block.rows.length, 1) + 3;
  });
  sheet.autoResizeColumns(1, widest);
  sheet.activate();
  return { success: true, year: year.label, employees: employeeRows.length };
}

// ---------------------------------------------------------------------------
// Notifications (MailApp)
// ---------------------------------------------------------------------------

/**
 * Sends one notification email. Never throws: returns { sent, to } or { sent: false, note }.
 * Reserved example addresses (example.com and similar) are skipped.
 */
function sendNotification_(to, subject, body) {
  const address = cleanText_(to);
  if (!address) return { sent: false, note: 'no email address is on file' };
  if (!/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(address)) return { sent: false, note: `"${address}" is not a valid email address` };
  if (/@(example\.(com|org|net)|[^@]+\.(example|test|invalid|localhost))$/i.test(address)) {
    return { sent: false, note: `${address} is an example address` };
  }
  try {
    if (MailApp.getRemainingDailyQuota() < 1) return { sent: false, note: 'the daily email quota of this Google account is used up' };
    MailApp.sendEmail(address, subject, body, { name: 'LeaveFlow' });
    return { sent: true, to: address };
  } catch (error) {
    return { sent: false, note: `the email to ${address} failed (${error.message})` };
  }
}

function requestLines_(request, ctx) {
  const lines = [
    `Request: ${request.id}`,
    `Employee: ${request.employeeName}`,
    `Leave type: ${request.leaveType}`,
    `Dates: ${formatRange_(request.startDate, request.endDate)}`,
    `Days: ${fmtDays_(requestDays_(request, ctx))}${isHalfDay_(request) ? ' (half day)' : ''}`
  ];
  if (request.reason) lines.push(`Reason: ${request.reason}`);
  return lines;
}

function emailFooter_(ctx, lead) {
  return [
    '',
    `${lead || 'Open the spreadsheet'} and choose Extensions > LeaveFlow > Open LeaveFlow:`,
    ctx.spreadsheet.getUrl(),
    '',
    'Sent by the LeaveFlow add-on for Google Sheets.'
  ];
}

function managerRequestSubject_(request, autoApproved) {
  const prefix = autoApproved ? 'Leave recorded' : 'Leave request';
  return `${prefix} ${request.id}: ${request.employeeName}, ${request.leaveType}, ${formatRange_(request.startDate, request.endDate)}`;
}

function managerRequestBody_(ctx, request, plan, autoApproved) {
  const intro = autoApproved
    ? `${request.employeeName} recorded ${fmtDays_(plan.days)} of ${request.leaveType}. This leave type needs no approval, so it was approved automatically.`
    : `${request.employeeName} has requested ${fmtDays_(plan.days)} of ${request.leaveType} and is waiting for your approval.`;
  const lines = ['Hello,', '', intro, ''].concat(requestLines_(request, ctx), ['', plan.balanceText]);
  if (plan.shortBy > 0) lines.push(`Note: this is ${fmtDays_(plan.shortBy)} more than the available balance.`);
  return lines.concat(emailFooter_(ctx, autoApproved ? '' : 'To approve or reject it, open the spreadsheet')).join('\n');
}

function employeeDecisionBody_(ctx, data, request, employee, decision, note, approver) {
  const lines = [
    'Hello,',
    '',
    `Your leave request was ${decision.toLowerCase()} by ${approver}.`,
    ''
  ].concat(requestLines_(request, ctx));
  if (note) lines.push('', `Comments: ${note}`);
  const leaveType = data.leaveTypes.find(type => sameText_(type.name, request.leaveType));
  if (employee && leaveType && request.startDate) {
    const year = leaveYearContaining_(request.startDate, ctx.settings);
    const balance = balanceFor_(employee, leaveType, year, data.requests, ctx);
    if (balance.available !== null) {
      lines.push('', `${leaveType.name} left: ${balance.available} of ${fmtDays_(balance.entitlement)} (leave year ${year.label}).`);
    }
  }
  return lines.concat(emailFooter_(ctx)).join('\n');
}

function managerCancellationBody_(ctx, request, previousStatus, user) {
  return ['Hello,', '', `This ${previousStatus.toLowerCase()} leave request was cancelled by ${user}. The days are available again.`, '']
    .concat(requestLines_(request, ctx), emailFooter_(ctx))
    .join('\n');
}

// ---------------------------------------------------------------------------
// Small helpers
// ---------------------------------------------------------------------------

function requestView_(request, ctx, access) {
  const days = requestDays_(request, ctx);
  const pending = request.status === STATUS.PENDING;
  const owner = access ? access.employees.find(item => sameText_(item.id, request.employeeId)) : null;
  const requestAccess = { managerEmail: request.managerEmail, employeeEmail: owner ? owner.email : '' };
  const decision = access && pending ? canApprove_(access.email, requestAccess, access.approvers) : { allowed: pending, reason: '' };
  return {
    id: request.id,
    employeeId: request.employeeId,
    employeeName: request.employeeName || request.employeeId,
    leaveType: request.leaveType,
    status: request.status || 'No status',
    startDate: request.startDate,
    endDate: request.endDate,
    dateText: hasValidRange_(request) ? formatRange_(request.startDate, request.endDate) : 'Dates missing or invalid',
    days: days,
    daysText: fmtDays_(days) + (isHalfDay_(request) ? ' (half day)' : ''),
    reason: request.reason,
    comments: request.comments,
    decidedBy: request.decidedBy,
    submittedText: request.submittedText,
    canDecide: pending && decision.allowed,
    decideNote: pending && !decision.allowed ? decision.reason : '',
    canCancel: request.status === STATUS.PENDING || request.status === STATUS.APPROVED
  };
}

function describeStatus_(status) {
  return status ? status.toLowerCase() : 'without a status';
}

function activeUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (error) {
    return '';
  }
}

/** Runs a read-modify-write under the document lock so simultaneous users do not collide. */
function withDocumentLock_(callback) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) throw new Error('LeaveFlow is busy with another change. Please try again in a moment.');
  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}

/** Text typed by users is stored as text, never as a formula, number or date. */
function asText_(value) {
  const text = String(value === null || value === undefined ? '' : value);
  const trimmed = text.trim();
  const special = /^[=+\-@']/.test(text) || /^[\d.,]+%?$/.test(trimmed) ||
    /^\d{1,4}[-/.]\d{1,2}([-/.]\d{1,4})?$/.test(trimmed) || /^(true|false)$/i.test(trimmed);
  return special && text ? `'${text}` : text;
}

function cleanText_(value) {
  if (value === null || value === undefined) return '';
  return String(value).trim();
}

function sameText_(a, b) {
  return cleanText_(a).toLowerCase() === cleanText_(b).toLowerCase();
}

function isNo_(value) {
  return value === false || /^(no|n|false|inactive)$/i.test(cleanText_(value));
}

function toBoolean_(value) {
  return value === true || value === 'true' || value === 'on';
}

function toNumberOrNull_(value) {
  if (typeof value === 'number') return isFinite(value) ? value : null;
  const text = cleanText_(value);
  if (!text) return null;
  const number = Number(text);
  return isFinite(number) ? number : null;
}

function round2_(value) {
  return Math.round(value * 100) / 100;
}

function fmtDays_(days) {
  const value = round2_(days);
  return `${value} day${Math.abs(value) === 1 ? '' : 's'}`;
}

function isDate_(value) {
  return Object.prototype.toString.call(value) === '[object Date]';
}

/** 'yyyy-MM-dd' for a valid date string, or null. */
function parseDateKey_(value) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(cleanText_(value));
  if (!match) return null;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  if (year < 1900) return null;
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null;
  return match[0];
}

/** Date cell (or 'yyyy-MM-dd' text) to a 'yyyy-MM-dd' key in the spreadsheet's time zone. */
function toDateKey_(value, timeZone) {
  if (isDate_(value)) return isNaN(value.getTime()) ? '' : Utilities.formatDate(value, timeZone, 'yyyy-MM-dd');
  return parseDateKey_(value) || '';
}

function toDateTimeText_(value, timeZone) {
  if (isDate_(value)) return isNaN(value.getTime()) ? '' : Utilities.formatDate(value, timeZone, 'yyyy-MM-dd HH:mm');
  return cleanText_(value);
}

/** Midnight of a 'yyyy-MM-dd' day in the spreadsheet's time zone, for writing to a cell. */
function toSheetDate_(key, ctx) {
  if (!ctx.dateCache[key]) ctx.dateCache[key] = Utilities.parseDate(key, ctx.timeZone, 'yyyy-MM-dd');
  return ctx.dateCache[key];
}

function keyToUtc_(key) {
  const parts = key.split('-').map(Number);
  return new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
}

function addDays_(key, days) {
  const date = keyToUtc_(key);
  date.setUTCDate(date.getUTCDate() + days);
  return date.toISOString().slice(0, 10);
}

function addMonths_(monthKey, months) {
  const year = Number(monthKey.slice(0, 4));
  const month = Number(monthKey.slice(5, 7)) - 1 + months;
  return new Date(Date.UTC(year, month, 1)).toISOString().slice(0, 7);
}

function dayDiff_(fromKey, toKey) {
  return Math.round((keyToUtc_(toKey).getTime() - keyToUtc_(fromKey).getTime()) / 86400000);
}

function weekday_(key) {
  return keyToUtc_(key).getUTCDay();
}

function maxKey_(a, b) {
  return a > b ? a : b;
}

function minKey_(a, b) {
  return a < b ? a : b;
}

/** Formats a 'yyyy-MM-dd' day (a calendar date, not a moment in time, so no time zone is involved). */
function formatKey_(key, pattern) {
  const date = keyToUtc_(key);
  const parts = {
    yyyy: String(date.getUTCFullYear()),
    MMMM: MONTH_NAMES[date.getUTCMonth()],
    MMM: MONTH_NAMES[date.getUTCMonth()].slice(0, 3),
    EEE: WEEKDAY_NAMES[date.getUTCDay()].slice(0, 3),
    d: String(date.getUTCDate())
  };
  return pattern.replace(/yyyy|MMMM|MMM|EEE|d/g, token => parts[token]);
}

function formatRange_(startKey, endKey) {
  if (startKey === endKey) return formatKey_(startKey, 'EEE d MMM yyyy');
  if (startKey.slice(0, 4) === endKey.slice(0, 4)) return `${formatKey_(startKey, 'EEE d MMM')} - ${formatKey_(endKey, 'EEE d MMM yyyy')}`;
  return `${formatKey_(startKey, 'EEE d MMM yyyy')} - ${formatKey_(endKey, 'EEE d MMM yyyy')}`;
}
