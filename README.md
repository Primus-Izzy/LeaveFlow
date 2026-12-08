# LeaveFlow

Track employee leave in Google Sheets: leave requests with working-day counts, manager approval with email notifications, yearly balances, a team calendar and reports.

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy) · **Repository:** https://github.com/Primus-Izzy/LeaveFlow · **Website:** https://primus-izzy.github.io/LeaveFlow/

## Features

- **One-click setup**: creates the *Employees*, *Leave Types*, *Leave Requests*, *Holidays*, *Leave Balances* and *Team Calendar* sheets. A new Employees sheet starts with three rows marked "(Example)" (with `example.com` addresses); the leave types Annual, Sick, Personal, Maternity and Paternity Leave are ready to edit. Running setup again only adds missing sheets and never changes your data.
- **Leave requests** from the sidebar or the *Submit Leave Request* dialog: employee, leave type, dates, an optional half day and a reason. Before you submit, LeaveFlow shows the number of working days and the balance left.
- **Correct leave days**: only working days count (Monday to Friday by default; any set of weekdays, such as Sunday to Thursday, in Leave Settings), public holidays are skipped, ranges may cross months and years, and a half day counts 0.5. LeaveFlow ships no national calendar: you add the holidays your organisation observes (a holiday can repeat every year) in Leave Settings or in the *Holidays* sheet.
- **Checks**: requests with no working days, overlapping requests for the same person, unknown or inactive employees and leave types, and (unless turned off) requests above the available balance are refused with a clear message.
- **Approval workflow**: pending requests appear in the sidebar with Approve and Reject buttons (a rejection needs a reason). The signed-in Google account is recorded as the approver, and only an approver may decide: the people on the approver list (Extensions > LeaveFlow > Manage Approvers, or Leave Settings) or, with no list, the manager named on the request. Nobody can approve or reject their own request; a refusal says why and changes nothing. Pending or approved requests can be cancelled by the employee, their manager or an approver. Leave types marked *Requires Approval: No* (Sick Leave by default) are approved automatically. Pending or approved requests can be cancelled.
- **Email notifications** (MailApp): the manager is emailed about new and cancelled requests, the employee about approvals and rejections, with the dates, days, comments and the balance left. Each kind can be turned off in Settings; example and invalid addresses are skipped.
- **Yearly balances**: for each employee and leave type, the entitlement, days taken (approved), pending and available for the current leave year, calculated from the requests. Annual Leave uses each employee's own entitlement and is prorated for people who start during the year. The leave year starts on any month and day you choose (1 January by default).
- **Team calendar**: a month view of approved and pending leave with weekends and holidays shaded, plus the *Team Calendar* sheet with one row per day of approved leave.
- **Reports**: *Generate Reports* writes the *Leave Report* sheet with days taken by employee and leave type, by month and by department for the current leave year.
- **Accrual and carry-over** (optional): save a rate (days per month or per leave year) for a leave type and entitlement is accrued from each employee's start date instead of being granted in full; unused days carry over up to a cap, days above the cap or a maximum balance are forfeited. *Accrued entitlement for* an employee on a date and **Apply Accrual and Carry-Over** (what is carried over and forfeited) are in the sidebar and the menu. Nothing accrues until you save a rate.
- **Leave Settings** dialog (working week, leave year, accrual, approvers, holidays, notifications) and a **Help** dialog with usage instructions.

Dates are stored and shown in the spreadsheet's time zone (File > Settings).

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. For each file in [`src/`](src/), create a file with the same name in the Apps Script editor and paste its contents: `Code.gs` (script file), and `sidebar.html`, `leave-request-form.html`, `team-calendar.html`, `settings.html`, `help.html` and `styles.html` (HTML files; enter the name without `.html`).
4. Open **Project Settings**, tick **Show "appsscript.json" manifest file in editor**, then replace the contents of `appsscript.json` with [`src/appsscript.json`](src/appsscript.json).
5. Save, then reload the spreadsheet. The LeaveFlow menu appears under **Extensions**.

**(b) With clasp**

```bash
npm install
npm run deploy -- login     # sign in to Google once
npm run deploy -- setup     # creates the Apps Script project and .clasp.json
npm run deploy -- push      # uploads src/
```

Then, in the Apps Script editor (`npm run deploy -- open`), choose **Deploy > Test deployments > Install** and open a spreadsheet to try it.

## Usage

1. **Extensions > LeaveFlow > Setup Leave System.** The sheets are created.
2. In the **Employees** sheet, replace the example rows with your team: a unique *Employee ID*, name, email, department, the manager's email, the start date, *Employment Status* (empty or "Active"; anything else hides the person) and the *Annual Leave Entitlement* in days.
3. Check the **Leave Types** sheet: *Max Days Per Year* is the yearly allowance (empty means no limit), *Requires Approval* "No" approves requests automatically, *Active* "No" hides a type.
4. **Extensions > LeaveFlow > Leave Settings**: choose the working week, when the leave year starts, add your public holidays (the list starts empty), name the approvers, and optionally save an accrual rule (rate, carry-over cap, maximum balance). Also here: proration of Annual Leave, the balance check and email notifications. **Manage Approvers** in the menu edits just the approver list.
5. **Extensions > LeaveFlow > Submit Leave Request** (or **New request** in the sidebar): choose the employee, leave type and dates, check the preview, then **Submit request**. The manager receives an email.
6. **Extensions > LeaveFlow > Open LeaveFlow**: under **Pending Requests**, an approver adds a comment and clicks **Approve**, or types a reason and clicks **Reject** (anyone else sees who may decide). The employee receives an email. **Recent Requests** lets you cancel a pending or approved request; **Leave Balance** shows anyone's balance.
7. **Extensions > LeaveFlow > View Team Calendar** shows who is away each day.
8. **Extensions > LeaveFlow > Generate Reports** writes the *Leave Report* sheet (rebuilt each time).
9. If you edit requests, employees or holidays directly in the sheets, choose **Extensions > LeaveFlow > Recalculate Balances**. The *Leave Balances* and *Team Calendar* sheets are calculated by LeaveFlow; edits to them are overwritten.
10. **Extensions > LeaveFlow > Help** explains all of this inside Sheets.

### How leave is counted

- Days requested = working days from the first to the last day, excluding non-working weekdays and holidays; a half day is 0.5.
- Balances are for the current leave year. Approved leave is *Taken*, pending leave is *Pending*, and *Available* = entitlement - taken - pending. Leave that spans two leave years counts towards each year by working day; last year's leave does not reduce this year's balance.
- Annual Leave entitlement = the employee's *Annual Leave Entitlement* (or the leave type's *Max Days Per Year* when empty). For someone who starts during the leave year it is prorated by the days remaining in the year, rounded to the nearest half day (can be turned off). Other leave types use *Max Days Per Year* for everyone.
- Without an accrual rule, entitlements are granted in full at the start of each leave year and unused leave is not carried over.
- With an accrual rule for a leave type, entitlement in a leave year = days accrued as of today (a monthly rule: the rate for each completed month of service in the leave year; a yearly rule: the full rate, or a share by completed months for someone who joined during the year) + unused days of the previous leave year up to the carry-over cap, never above the maximum balance. Days above the cap or the maximum are forfeited. A request cannot use days that have not accrued yet (unless the balance check is turned off). Employees without a Start Date keep the fixed entitlement and are listed as skipped. Because balances are calculated from the rule and the requests, **Apply Accrual and Carry-Over** only rewrites the calculated *Leave Balances* sheet and reports the totals; it cannot lose data.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Create and update the LeaveFlow sheets (employees, leave types, requests, holidays, balances, team calendar and report) in the spreadsheet where you use the add-on, and read them for the sidebar and dialogs. It cannot open any other file. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the LeaveFlow menu, the sidebar and the request form, team calendar, settings and help dialogs inside Google Sheets. |
| `https://www.googleapis.com/auth/script.send_mail` | Send the notification emails about new, approved, rejected and cancelled requests from your account (MailApp). LeaveFlow cannot read your mail. |
| `https://www.googleapis.com/auth/userinfo.email` | Read your email address to record you as the approver of a request, to check you are allowed to decide it (and are not the employee), and to preselect your own employee record. |

## Privacy

LeaveFlow reads and writes only the spreadsheet you use it in. Employee details, leave requests, balances and reports stay in that spreadsheet in your Google account; anyone you share the spreadsheet with can see them. Settings (working week, leave year, accrual rule), the approver list and the last request number are stored in the spreadsheet's document properties. The only data that leaves the spreadsheet are the notification emails, sent through Gmail from your account to the employee and manager addresses in the Employees sheet (they contain the employee name, leave type, dates, days, reason, comments, remaining balance and a link to the spreadsheet). LeaveFlow does not call any external service and does not collect analytics.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # renders the sidebar and dialogs in headless Chromium (needs: npx playwright install chromium)
npm run check     # readable static-check report
```

Layout:

- `src/` - the add-on: `Code.gs` (server), `sidebar.html`, `leave-request-form.html`, `team-calendar.html`, `settings.html`, `help.html`, `styles.html` (shared CSS), `appsscript.json`
- `test/` - unit tests (`leaveflow.test.mjs`) plus the generic static and smoke tests
- `test-ui/` - browser tests: the generic click-through (`ui.test.mjs`) and the scripted main flows (`leaveflow-flows.test.mjs`)
- `tools/` - static checker, Apps Script mock runtime, UI harness and clasp deploy helper
- `specs/` - original design notes; they describe a much larger HR system (web app, payroll integrations, multi-level workflows) than this add-on implements

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: https://github.com/Primus-Izzy/LeaveFlow. Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT. See [LICENSE](LICENSE).
