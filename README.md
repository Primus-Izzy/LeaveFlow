# LeaveFlow

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

LeaveFlow is a Google Sheets add-on designed to simplify employee leave tracking and absence management. It provides a centralized system for employees to request leave, for managers to approve or reject requests, and for HR to maintain accurate records of leave balances. This tool streamlines the entire leave management process, reducing administrative burden and improving transparency.

## 1a. Current implementation status

Sections 2 onward describe the intended product. This is what the code in this folder actually does today.

**Working**

*   Request submission, leave balances, team calendar and the request list.
*   **Days are counted as working days.** `daysRequested` excludes Saturdays and Sundays, and a request is rejected outright if the range contains no working days or if the employee's available balance does not cover it.
*   **Approvals record the real approver.** `updateRequestStatus` writes `Session.getActiveUser().getEmail()` into `Approved By`. The hardcoded `manager@company.com` is gone.
*   **Approvals are authorized.** Approve/reject is refused unless the signed-in user is on the configured approver list (LeaveFlow > Manage Approvers, stored in document properties). If no list is configured, only the address in the request's `Manager Email` column may decide it. Nobody can decide their own request, and an already-decided request cannot be re-decided. Refusals return a clear message and write nothing.
*   **Manager notification is a real email.** `sendManagerNotification` sends via `MailApp` and returns whether it went out; the submission message states plainly whether the manager was emailed and why not if it failed. No more "Email sent" log for mail that never left.

**Not implemented**

*   Approving directly from the notification email (approval happens in the sidebar).
*   Leave accrual over time — entitlements are static per employee.
*   "Generate Reports" is an informational dialog, not a report.

**Scopes** (`appsscript.json`): `spreadsheets.currentonly`, `script.container.ui`, `script.send_mail` (manager notifications), `userinfo.email` (approver identity and authorization).

## 2. Core Features

*   **Leave Request Submission:**
    *   Employees can submit leave requests (e.g., vacation, sick leave, personal leave) through a simple form.
*   **Approval Workflow:**
    *   Managers receive notifications for new leave requests and can approve or reject them directly from the sheet or via email.
*   **Leave Balance Tracking:**
    *   Automatically tracks each employee's leave balances (accrued, taken, remaining).
*   **Team Calendar View:**
    *   Visualize team absences on a calendar to easily see who is out of office.
*   **Reporting:**
    *   Generate reports on leave trends, absenteeism, and leave balances.

## 3. Technical Stack

*   **Backend:** Google Apps Script, using installable triggers for form submissions and email notifications.
*   **Frontend:** A sidebar built with HTML Service for leave request forms and approval interfaces. The team calendar view will be primarily within the Google Sheet itself.
*   **Data Storage:** All leave data and employee leave balances will be stored in the user's Google Sheet.

## 4. Implementation Roadmap

### Phase 1: Leave Request & Basic Approval (MVP)
*   Implement the core functionality for employees to submit leave requests.
*   Managers can approve/reject requests by updating a status in the sheet.
*   Basic leave balance tracking.

### Phase 2: Email Notifications & Automated Balance Update
*   Send email notifications for new requests and approval/rejection status.
*   Automatically update leave balances upon approval.

### Phase 3: Team Calendar View
*   Develop a visual team calendar to show absences.

### Phase 4: Advanced Policies & Reporting
*   Allow for configuration of different leave policies (e.g., accrual rates, carry-over rules).
*   Generate detailed reports on leave usage.

## 5. Market and Competition

*   **Target Audience:** Small to medium-sized businesses, HR departments, and team managers.
*   **Key Competitors:** Dedicated HR software with leave management modules (e.g., BambooHR, Gusto). Many Google Sheets leave tracker templates exist.
*   **Competitive Advantage:**
    *   **Simplicity:** Provides a straightforward approach to leave management without the complexity of enterprise HR software.
    *   **Integration:** Seamlessly integrated with Google Sheets and Gmail.
    *   **Cost-Effective:** A free alternative to paid leave management systems.

## 6. Go-To-Market Strategy

*   **Positioning:** "Simplify leave management for your team."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials on best practices for leave management and how LeaveFlow can streamline HR processes.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   **Email quota:** The number of emails that can be sent per day is limited.
    *   **Script runtime:** Processing very large numbers of leave requests could be slow.
*   **Important Considerations:**
    *   The add-on will handle sensitive employee data, so security and privacy considerations are paramount.
    *   The user interface should be designed to be as clear and simple as possible.
