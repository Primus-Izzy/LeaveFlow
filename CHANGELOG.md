# Changelog

## 1.1.0 - 2026-12-08

### Fixed

- **Submit Leave Request** in the menu crashed: its dialog (`leave-request-form.html`) was never written. It now opens a working request form.
- After setup the sidebar could not load employees, requests or balances, because the server sent `Date` objects (which `google.script.run` turns into `null`): no request could be submitted, approved or rejected from the sidebar. All data now reaches the sidebar as text and numbers.
- **Setup Leave System** erased every sheet when run again (all employees, requests, balances and calendar entries). It now creates only missing sheets.
- Days requested counted calendar days, weekends included (Friday to Monday was 4 days), and an end date before the start date gave a negative number. Only working days are counted now, holidays are skipped, and invalid ranges are refused.
- Dates from the date pickers were saved as midnight UTC, so they showed one day early in time zones west of UTC. Dates are now midnight in the spreadsheet's time zone.
- Manager notifications were simulated (the email was commented out while a log said "Email sent"). Notifications are now sent with MailApp.
- Approving a request twice doubled the days taken, made the pending balance negative and duplicated the calendar entries; unknown request IDs reported success. Only pending requests can be decided, and unknown or duplicate IDs give an error.
- Every decision was recorded as made by the placeholder `manager@company.com`; the signed-in user is now the approver.
- Balances never reset (leave from previous years kept reducing them), blank cells were added as text, and employees or leave types added after setup had no balance at all. Balances are now calculated from the requests for each leave year.
- Request IDs were the last six digits of a timestamp and repeated every 16 minutes. IDs are now sequential (LR0001, LR0002, ...) and never reused.
- The *Requires Approval* column was ignored: sick leave waited for approval. Leave types that need no approval are approved automatically.
- The team calendar listed weekends and kept duplicates. It is now rebuilt from approved requests, working days only.
- Employee IDs typed as numbers or with leading zeros did not match; IDs, statuses and leave types are compared without regard to case and type.
- Text that starts with `=`, `+`, `-` or `@` in a reason or comment was saved as a formula; it is stored as text.
- No validation: unknown leave types, inactive employees, overlapping requests and requests above the balance were accepted; submitting before setup showed `TypeError` messages. All are refused with clear messages.
- Sidebar: the success message disappeared immediately, "Recent Requests" showed the oldest requests, errors only reached the browser console or an `alert()`, sheet data was inserted into the page without HTML escaping, inline handlers interpolated request IDs into JavaScript, default dates came from UTC, and the two date fields overflowed the 300 px sidebar.
- `createAddonMenu('LeaveFlow')` passed an argument the API does not take; the sidebar asked for a 400 px width that Sheets ignores.
- Anyone who could open the sidebar could approve any request (including their own). Only approvers (or the request's manager) can decide now, and the check no longer depends on the employee's status being exactly `Active`.
- Dates were read in the script's time zone instead of the spreadsheet's, so a date could move by a day; the manifest now uses `Etc/UTC` and nothing is hard-coded.

### Added

- Working-day preview in the request forms (days and the balance left), half-day requests, and cancellation of pending or approved requests.
- Employee emails for approvals and rejections (with comments and the remaining balance) and manager emails for cancellations.
- *Holidays* sheet: listed dates are never counted as leave days.
- Leave years (starting in any month), proration of Annual Leave for people who start during the year, and an option to allow requests above the balance.
- **Team Calendar** dialog: a month view of approved and pending leave.
- **Generate Reports** writes a *Leave Report* sheet (days by employee and leave type, by month and by department); it was a "coming soon" message.
- **Recalculate Balances**, **Leave Settings** and an HTML **Help** dialog with usage instructions.
- Approvers: **Manage Approvers** (menu) or the Leave Settings dialog; only approvers, or with no list the manager named on the request, can approve or reject, nobody can decide their own request, and the sidebar shows who may decide. Cancelling is limited to the employee, their manager and approvers.
- Any working week (for example Sunday to Thursday) and a public-holiday list that starts empty, with add and remove in the settings dialog and holidays that repeat every year (*Repeats Every Year* column; Holidays sheets of version 1.0 still work).
- Optional accrual rule (monthly or per leave year, rate, maximum balance, carry-over cap) for any leave type, with the leave year starting on any month and day; **Apply Accrual and Carry-Over** reports what is carried over and forfeited, and the sidebar shows an employee's accrued entitlement on any date. The owner's earlier document properties for the working week and accrual are still read.
- **Leave Rules** section in the sidebar (working week, holiday count, accrual).
- Document lock around every change so simultaneous users cannot create duplicate IDs or overwrite each other.
- Unit tests (`test/leaveflow.test.mjs`), a browser flow test (`test-ui/leaveflow-flows.test.mjs`), README, TESTING.md and Marketplace listing data.

### Changed

- *Leave Balances* and *Team Calendar* are calculated sheets (with a warning-only protection); *Leave Balances* has a new *Leave Year* column.
- Example employees are labelled "(Example)" and use `example.com` addresses, which are never emailed.
- The sidebar shares its styles with the new dialogs (`styles.html`).
- OAuth scopes: the add-on now also asks to send email as you (`script.send_mail`) and for your email address (`userinfo.email`).
- The menu item **Settings** is now **Leave Settings** and holds the working week, leave year, accrual rule, approvers, holidays and notifications. The manifest time zone is `Etc/UTC`.

### Removed

- Nothing.

## 1.0.0

- Original release.
