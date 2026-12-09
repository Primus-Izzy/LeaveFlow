# Publishing LeaveFlow on the Google Workspace Marketplace

This guide takes LeaveFlow from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for LeaveFlow and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/LeaveFlow/ |
| Privacy policy | https://primus-izzy.github.io/LeaveFlow/privacy.html |
| Terms of service | https://primus-izzy.github.io/LeaveFlow/terms.html |
| Support | https://github.com/Primus-Izzy/LeaveFlow/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "LeaveFlow" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > LeaveFlow**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `leaveflow`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `LeaveFlow` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the LeaveFlow menu, the sidebar and the request form, team calendar, settings and help dialogs inside Google Sheets. |
| `https://www.googleapis.com/auth/script.send_mail` | Send email as you | Sends the notification emails about new, approved, rejected and cancelled leave requests from the user's account to the employee and manager addresses in the Employees sheet. LeaveFlow cannot read any mail. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Creates and updates the LeaveFlow sheets (employees, leave types, requests, holidays, balances, team calendar and report) in the spreadsheet where the add-on is used, and reads them for the sidebar and dialogs. It cannot access any other file. |
| `https://www.googleapis.com/auth/userinfo.email` | See your primary Google Account email address | Reads the signed-in user's email address to record who approved or rejected a request, to check the user is an approver (and not the employee), and to preselect the user's own employee record. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing LeaveFlow, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "LeaveFlow 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/LeaveFlow/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | LeaveFlow |
| Short description (200 characters max) | Request leave with working-day counts, approve it with email notifications, track yearly balances per employee and see who is away on a team calendar, all in your spreadsheet. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | HR & legal |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/LeaveFlow/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/LeaveFlow/privacy.html |
| Support URL | https://github.com/Primus-Izzy/LeaveFlow/issues |

Detailed description to paste:

```text
LeaveFlow turns a Google Sheets spreadsheet into a simple leave management system for small teams. One click creates sheets for employees, leave types, requests, public holidays, balances and a team calendar.

Employees or HR submit requests from the sidebar or a dialog. LeaveFlow counts only working days, skips the holidays you list, supports half days, and shows the balance left before the request is sent. Overlapping requests and requests above the balance are refused with a clear message.

Approvers (a list you set, or the manager named on the request) approve or reject pending requests in the sidebar with a comment; nobody can decide their own request. The manager is emailed about new requests and the employee about the decision, with the dates, days and remaining balance. Leave types that need no approval, such as sick leave, are approved automatically.

Balances are calculated from the requests for each leave year: approved leave is taken, pending leave is reserved, and Annual Leave is prorated for people who start during the year. You choose the working week, add your own public holidays and, if you want accrual, set a monthly or yearly rule with a carry-over cap and a maximum balance. A month calendar shows who is away, and a report sheet summarises days taken by employee, month and department.

LeaveFlow only works with the spreadsheet you open it in. Your data stays in that spreadsheet; the only thing it sends are the notification emails, from your own account.

Features:
- One-click setup of employee, leave type, request, holiday, balance and calendar sheets
- Leave requests with a working-day count and balance preview
- Working week of your choice; weekends and your own public holidays (also yearly repeating ones) are never counted; half days count 0.5
- Approve or reject in the sidebar, with comments; only approvers (or the request's manager) can decide, never the employee
- Email notifications to managers and employees (MailApp)
- Automatic approval for leave types that need none
- Yearly balances per employee and leave type, with proration for new starters
- Optional accrual rule (monthly or yearly) with carry-over cap and maximum balance
- Leave year starting on any month and day
- Month view team calendar of approved and pending leave
- Leave report by employee, month and department
- Setup never overwrites existing data

How to use:
1. Open a spreadsheet and choose Extensions > LeaveFlow > Setup Leave System.
2. Replace the example employees in the Employees sheet with your team, including email, manager email and start date.
3. Choose Extensions > LeaveFlow > Leave Settings to set your working week, leave year, public holidays, approvers and, if you use one, an accrual rule.
4. Choose Extensions > LeaveFlow > Submit Leave Request, pick the employee, leave type and dates, and submit.
5. Open Extensions > LeaveFlow > Open LeaveFlow: approvers approve or reject pending requests there, and balances and accrued entitlement are shown.
6. Use View Team Calendar to see who is away and Generate Reports for the Leave Report sheet.

LeaveFlow is free and open source: https://github.com/Primus-Izzy/LeaveFlow
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
