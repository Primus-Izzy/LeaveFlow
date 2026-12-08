// Browser test of LeaveFlow's main flows with real data: setup from the sidebar, requesting leave
// with the working-day preview, approving, rejecting and cancelling, the request form dialog, the
// team calendar and settings. The generic ui.test.mjs only clicks through an empty spreadsheet.
//
// Requires Playwright with Chromium: npx playwright install chromium
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';
import { loadPlaywright, bridgeScript } from '../tools/ui-harness.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const pw = loadPlaywright();
const EMPLOYEE_HEADERS = ['Employee ID', 'First Name', 'Last Name', 'Email', 'Department', 'Manager Email', 'Start Date', 'Employment Status', 'Annual Leave Entitlement'];
const XSS_NAME = '<img src=x onerror="window.__xss=1">';

/** Open an rt.state.ui entry in Chromium with google.script.run wired to the mock runtime. */
async function openUi(browser, rt, ui, viewport) {
  const page = await browser.newPage({ viewport });
  const errors = [];
  page.on('pageerror', e => errors.push(`page error: ${e.message}`));
  page.on('console', m => m.type() === 'error' && errors.push(`console.error: ${m.text()}`));
  await page.exposeBinding('__gasCall', async (_source, name, argsJson) => {
    try {
      const value = rt.callFromClient(name, ...JSON.parse(argsJson));
      for (const p of rt.state.clientProblems.splice(0)) errors.push(`unsendable: ${p.problems.join('; ')}`);
      return JSON.stringify({ ok: true, value: value === undefined ? null : value });
    } catch (e) {
      return JSON.stringify({ ok: false, error: e.message });
    }
  });
  await page.exposeBinding('__gasHost', async () => {});
  const bridge = `<script>${bridgeScript(rt.functionNames().filter(n => !n.endsWith('_')))}</script>`;
  await page.setContent(ui.html.replace(/<head[^>]*>/i, m => m + bridge), { waitUntil: 'load' });
  return { page, errors };
}

function onWeekday(y, m, d, weekday) {
  const date = new Date(Date.UTC(y, m - 1, d));
  while (date.getUTCDay() !== weekday) date.setUTCDate(date.getUTCDate() + 1);
  return date.toISOString().slice(0, 10);
}
const addDays = (key, n) => new Date(Date.parse(key) + n * 86400000).toISOString().slice(0, 10);

async function fillDate(page, selector, value) {
  await page.fill(selector, value);
  await page.dispatchEvent(selector, 'change');
}

test('request, approve, reject and cancel leave in the sidebar; form, calendar and settings dialogs', { skip: !pw && 'playwright is not installed', timeout: 180000 }, async () => {
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'HR', sheets: { Sheet1: [['Notes']] } }, user: { email: 'grace@acme.co' } });
  rt.open('FULL');
  rt.call('openSidebar');
  const sidebar = rt.lastUi();

  const browser = await pw.chromium.launch();
  try {
    const { page, errors } = await openUi(browser, rt, sidebar, { width: 300, height: 900 });
    const text = selector => page.textContent(selector);
    const requestCell = (id, header) => {
      const [headers, ...rows] = rt.values('Leave Requests');
      return rows.find(r => r[0] === id)[headers.indexOf(header)];
    };

    // First run: the sidebar offers setup.
    await page.waitForSelector('#setupPanel:not(.hidden)');
    await page.click('#setupButton');
    await page.waitForSelector('#mainPanel:not(.hidden)');
    assert.match(await text('#message'), /Created: Employees, Leave Types/);
    assert.equal(await page.locator('#employeeSelect option').count(), 4, 'three example employees');

    // Replace the examples with a real team (one name tries to inject markup).
    rt.eval("SpreadsheetApp.getActive().getSheetByName('Employees').getRange('A2:I').clearContent()");
    const start = new Date(Date.UTC(2019, 0, 7, 12));
    rt.setValues('Employees', [EMPLOYEE_HEADERS,
      ['E100', 'Ada', 'Lovelace', 'ada@acme.co', 'Engineering', 'grace@acme.co', start, 'Active', 20],
      ['E200', 'Alan', XSS_NAME, 'alan@acme.co', 'Research', 'grace@acme.co', start, 'Active', 25],
      ['E300', 'Grace', 'Hopper', 'grace@acme.co', 'Engineering', 'boss@acme.co', start, 'Active', 25],
    ]);
    await page.click('text=Refresh');
    await page.waitForFunction(() => document.querySelectorAll('#employeeSelect option').length === 4 && document.querySelector('#employeeSelect').value === 'E300');
    assert.equal(await page.inputValue('#balanceEmployeeSelect'), 'E300', 'the signed-in user is preselected');
    assert.equal(await page.locator('#employeeSelect img').count(), 0);

    // Request a working week: the preview counts working days and shows the balance left.
    const year = Number(rt.callFromClient('getLeaveData').leaveYear.label);
    const monday = onWeekday(year, 3, 1, 1);
    await page.click('text=New request');
    await page.selectOption('#employeeSelect', 'E100');
    await page.selectOption('#leaveTypeSelect', 'Annual Leave');
    await fillDate(page, '#startDate', addDays(monday, -3)); // Friday
    await fillDate(page, '#endDate', addDays(monday, 4)); // next Friday
    await page.fill('#reason', '=HYPERLINK("http://x")');
    await page.waitForFunction(() => /6 days \(working days\)/.test(document.querySelector('#preview').textContent));
    assert.match(await text('#preview'), /Annual Leave: 14 of 20 days left after this request/);
    await page.click('#submitButton');
    await page.waitForFunction(() => /LR0001 submitted for approval: 6 days/.test(document.querySelector('#message').textContent));
    assert.match(await text('#message'), /The manager \(grace@acme\.co\) was notified by email/);
    assert.ok(await page.isHidden('#requestForm'));
    assert.equal(requestCell('LR0001', 'Reason'), '=HYPERLINK("http://x")');
    assert.deepEqual(rt.formulas('Leave Requests'), []);
    assert.equal(rt.state.emails.at(-1).to, 'grace@acme.co');

    // An overlapping request is explained in the preview and refused on submit.
    await page.click('text=New request');
    await page.selectOption('#employeeSelect', 'E100');
    await page.selectOption('#leaveTypeSelect', 'Annual Leave');
    await fillDate(page, '#startDate', monday);
    await fillDate(page, '#endDate', monday);
    await page.waitForFunction(() => document.querySelector('#preview').classList.contains('error'));
    assert.match(await text('#preview'), /already has pending leave .*\(LR0001\)/);
    await page.click('#submitButton');
    await page.waitForSelector('#requestResult .message.error');
    await page.click('#requestForm >> text=Close');

    // Approve with a comment.
    const card = page.locator('#pendingContainer .request-item[data-id="LR0001"]');
    assert.match(await card.textContent(), /Ada Lovelace/);
    await card.locator('.decision-comment').fill('Enjoy the break');
    await card.locator('text=Approve').click();
    await page.waitForFunction(() => /LR0001 approved/.test(document.querySelector('#message').textContent));
    assert.equal(requestCell('LR0001', 'Status'), 'Approved');
    assert.equal(requestCell('LR0001', 'Approved By'), 'grace@acme.co');
    assert.equal(requestCell('LR0001', 'Comments'), 'Enjoy the break');
    assert.equal(rt.state.emails.at(-1).to, 'ada@acme.co');
    await page.waitForSelector('#pendingContainer .empty-state');
    await page.selectOption('#balanceEmployeeSelect', 'E100');
    await page.waitForFunction(() => /14 of 20 left/.test(document.querySelector('#balanceContainer').textContent));
    assert.equal(await text('#approvedRequests'), '1');
    assert.equal(await text('#totalDaysOff'), '6');

    // Reject: a reason is required.
    await page.click('text=New request');
    await page.selectOption('#employeeSelect', 'E200');
    await page.selectOption('#leaveTypeSelect', 'Personal Leave');
    await fillDate(page, '#startDate', addDays(monday, 7));
    await fillDate(page, '#endDate', addDays(monday, 8));
    await page.waitForFunction(() => /2 days/.test(document.querySelector('#preview').textContent));
    await page.click('#submitButton');
    await page.waitForFunction(() => /LR0002 submitted/.test(document.querySelector('#message').textContent));
    const second = page.locator('#pendingContainer .request-item[data-id="LR0002"]');
    assert.ok((await second.textContent()).includes(XSS_NAME), 'the name is shown as text');
    await second.locator('text=Reject').click();
    assert.match(await text('#message'), /Enter a reason/);
    assert.equal(requestCell('LR0002', 'Status'), 'Pending');
    await second.locator('.decision-comment').fill('Quarter-end close');
    await second.locator('text=Reject').click();
    await page.waitForFunction(() => /LR0002 rejected/.test(document.querySelector('#message').textContent));
    assert.equal(requestCell('LR0002', 'Status'), 'Rejected');
    assert.match(rt.state.emails.at(-1).body, /Comments: Quarter-end close/);

    // Cancel the approved request from Recent Requests (two-step confirmation).
    const recent = page.locator('#recentContainer .request-item[data-id="LR0001"]');
    await recent.locator('text=Cancel request').click();
    await recent.locator('text=Yes, cancel it').click();
    await page.waitForFunction(() => /LR0001 cancelled/.test(document.querySelector('#message').textContent));
    assert.equal(requestCell('LR0001', 'Status'), 'Cancelled');
    assert.equal(rt.values('Team Calendar').length, 1, 'cancelled leave leaves the calendar');
    await page.waitForFunction(() => /20 of 20 left/.test(document.querySelector('#balanceContainer').textContent));
    assert.equal(await page.evaluate(() => window.__xss), undefined, 'no injected script ran');
    assert.deepEqual(errors, []);
    await page.close();

    // The request form dialog: a half day.
    rt.call('showLeaveRequestForm');
    const form = await openUi(browser, rt, rt.lastUi(), { width: 460, height: 640 });
    await form.page.waitForSelector('#requestForm:not(.hidden)');
    await form.page.selectOption('#employeeSelect', 'E300');
    await form.page.selectOption('#leaveTypeSelect', 'Sick Leave');
    assert.match(await form.page.textContent('#leaveTypeHint'), /Approved automatically/);
    await fillDate(form.page, '#startDate', addDays(monday, 14));
    await form.page.check('#halfDay');
    await form.page.dispatchEvent('#halfDay', 'change');
    assert.ok(await form.page.isDisabled('#endDate'));
    await form.page.waitForFunction(() => /Half a day/.test(document.querySelector('#preview').textContent));
    await form.page.click('#submitButton');
    await form.page.waitForSelector('#donePanel:not(.hidden)');
    assert.match(await form.page.textContent('#doneText'), /LR0003 recorded and approved automatically .*0\.5 days/);
    assert.equal(requestCell('LR0003', 'Days Requested'), 0.5);
    assert.deepEqual(form.errors, []);
    await form.page.close();

    // The team calendar dialog: navigate to the month of the half day.
    rt.call('showTeamCalendar');
    const calendar = await openUi(browser, rt, rt.lastUi(), { width: 920, height: 660 });
    await calendar.page.waitForFunction(() => document.querySelectorAll('.day').length > 27);
    const monthIndex = key => Number(key.slice(0, 4)) * 12 + Number(key.slice(5, 7));
    const target = addDays(monday, 14);
    const steps = monthIndex(target) - monthIndex(rt.callFromClient('getLeaveData').today);
    for (let i = 0; i < Math.abs(steps); i++) {
      const title = await calendar.page.textContent('#monthTitle');
      await calendar.page.click(steps < 0 ? '#previousButton' : '#nextButton');
      await calendar.page.waitForFunction(old => document.querySelector('#monthTitle').textContent !== old, title);
    }
    const expectedTitle = new Date(`${target}T12:00:00Z`).toLocaleString('en-US', { month: 'long', year: 'numeric', timeZone: 'UTC' });
    assert.equal(await calendar.page.textContent('#monthTitle'), expectedTitle);
    assert.match(await calendar.page.textContent('#calendar'), /Grace Hopper \(½\)/);
    assert.match(await calendar.page.textContent('#absenceList'), /Sick Leave/);
    assert.deepEqual(calendar.errors, []);
    await calendar.page.close();

    // Settings: Friday becomes a day off.
    rt.call('showLeaveSettings');
    const settings = await openUi(browser, rt, rt.lastUi(), { width: 500, height: 700 });
    await settings.page.waitForSelector('#settingsForm:not(.hidden)');
    assert.ok(await settings.page.isChecked('input[name="workingDay"][value="5"]'));
    await settings.page.uncheck('input[name="workingDay"][value="5"]');
    await settings.page.uncheck('#notifyEmployees');
    await settings.page.click('#saveButton');
    await settings.page.waitForFunction(() => /Settings saved/.test(document.querySelector('#message').textContent));
    const saved = JSON.parse(rt.state.properties.document.get('LEAVEFLOW_SETTINGS'));
    assert.deepEqual(saved.workingDays, [1, 2, 3, 4]);
    assert.equal(saved.notifyEmployees, false);
    assert.equal(rt.callFromClient('previewLeaveRequest', { employeeId: 'E100', leaveType: 'Annual Leave', startDate: addDays(monday, 21), endDate: addDays(monday, 25) }).days, 4);

    // Holidays, approvers and the accrual rule from the same dialog; the sidebar's Leave Rules follow.
    const holidayDate = addDays(monday, 22);
    await settings.page.fill('#holidayDate', holidayDate);
    await settings.page.fill('#holidayName', 'Founders Day');
    await settings.page.check('#holidayRepeats');
    await settings.page.click('#addHolidayButton');
    await settings.page.waitForFunction(() => /Founders Day \(every year\)/.test(document.querySelector('#holidayList').textContent));
    assert.deepEqual(rt.values('Holidays').slice(1).map(r => [r[1], r[2]]), [['Founders Day', 'Yes']]);
    assert.equal(rt.callFromClient('previewLeaveRequest', { employeeId: 'E100', leaveType: 'Annual Leave', startDate: addDays(monday, 21), endDate: addDays(monday, 25) }).days, 3, 'the holiday is not counted');
    await settings.page.fill('#approvers', 'grace@acme.co, hr@acme.co');
    await settings.page.fill('#accrualRate', '2');
    await settings.page.fill('#accrualCarryOverCap', '5');
    await settings.page.click('#saveButton');
    await settings.page.waitForFunction(() => /Settings saved/.test(document.querySelector('#message').textContent));
    assert.equal(rt.state.properties.document.get('leaveflow.approvers'), 'grace@acme.co,hr@acme.co');
    assert.deepEqual(JSON.parse(rt.state.properties.document.get('LEAVEFLOW_SETTINGS')).accrual, { leaveType: 'Annual Leave', frequency: 'monthly', rate: 2, maxBalance: null, carryOverCap: 5 });
    rt.call('openSidebar');
    const side = await openUi(browser, rt, rt.lastUi(), { width: 300, height: 900 });
    const sp = side.page;
    const stext = selector => sp.textContent(selector);
    await sp.waitForFunction(() => !document.querySelector('#accrualPanel').classList.contains('hidden'));
    assert.match(await stext('#rulesContainer'), /Working week\s*Mon, Tue, Wed, Thu/);
    assert.match(await stext('#rulesContainer'), /Public holidays\s*1/);
    assert.match(await stext('#rulesContainer'), /Accrual\s*2 days per month of Annual Leave/);
    await sp.selectOption('#accrualEmployeeSelect', 'E100');
    await sp.click('#accrualButton');
    await sp.waitForFunction(() => /Accrued: [\d.]+ day\(s\) of Annual Leave/.test(document.querySelector('#accrualContainer').textContent));
    assert.match(await stext('#accrualContainer'), /2 day\(s\) per month x \d+ completed month\(s\)/);
    await sp.click('#applyAccrualButton');
    await sp.waitForFunction(() => /Annual Leave balances? calculated for the leave year starting/.test(document.querySelector('#applyAccrualResult').textContent));
    await settings.page.click('#holidayList button:has-text("Remove")');
    await settings.page.waitForFunction(() => /No public holidays yet/.test(document.querySelector('#holidayList').textContent));
    assert.equal(rt.values('Holidays').slice(1).filter(r => r[1]).length, 0);
    assert.deepEqual(settings.errors, []);
    assert.deepEqual(side.errors, []);
  } finally {
    await browser.close();
  }
});
