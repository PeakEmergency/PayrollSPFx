# peak-timesheets

SharePoint Framework web part for Peak Emergency timesheets. The user picks Admin, Instructor or Medic, picks their name from the `Employees` list, fills in a grid laid out like the Excel template, and submits. On submit the web part:

1. records the submission in the `Timesheet Submissions` list (status `Pending`), with the email's To, Subject and Body ready in hidden columns;
2. fills a copy of the real template from the `Timesheet Templates` library and attaches it to the list item;
3. sets the item to `Queued` (or to `Email failed` with the error text if step 2 fails).

Both forms have a **Send a copy to me** Yes/No choice. Yes shows a **Send copy to** box; the address is added to `Email To` (separated by `;`), so the same email also goes to the submitter. It's only used on Submit, never on Save, and it isn't stored with a draft.

A Power Automate flow then emails `Queued` items from the shared `schedule@peakemergencytraining.onmicrosoft.com` mailbox to accounts (default `accounting@peakemergency.com`) and sets `Sent` or `Email failed`. Submitters don't need a mailbox of their own; the body names the real sender and their email. **Temporarily the emails are sent from `admin.peakemergency@gmail.com` instead: see [Temporary Gmail sender](#temporary-gmail-sender).**

Design: `docs/superpowers/specs/2026-10-30-timesheet-webpart-design.md`.

## Prerequisites

- SPFx 1.24.0. Node.js 22 LTS (`>=22.14.0 <23`), see the [SPFx compatibility table](https://learn.microsoft.com/sharepoint/dev/spfx/compatibility).
- A SharePoint tenant app catalog.

Keep the repo out of OneDrive sync if you can: OneDrive locks files in `node_modules`, `jest-output` and `lib*`, which makes `npm install` very slow and can make builds fail with `EPERM`.

## Develop

```bash
npm install
npm test          # Heft build + Jest (unit tests for parsing, pay, validation, Excel fill, submission flow)
npm run start     # serve for the hosted workbench: <site>/_layouts/15/workbench.aspx
```

## Package and deploy

```bash
npm run build     # production build + package-solution
```

The package is `sharepoint/solution/peak-timesheets.sppkg`.

1. Upload the `.sppkg` to the tenant app catalog and deploy it.
2. Provision the list and the template library on the site that hosts the web part. Open any page of that site as a site owner, press F12, and paste `provisioning/provision-timesheets.js` into the console (set `ACCOUNTS_GROUP` at the top first). It uses SharePoint REST with your browser login, and is safe to rerun. It creates:
   - `Timesheet Submissions`, with attachments on and item-level security (users read and edit only their own items). The site Members group gets **Contribute** on this list, not Edit, because Edit includes *Manage Lists*, which bypasses item-level security. The accounts group (a SharePoint group) gets **Edit**, so it sees all items. People who submit timesheets must be site Members.
   - `Timesheet Templates`. Upload the four `.xlsx` files (including `Expense Report Template.xlsx`) from `Templates/xlsx` into it. The script prints the library URL; put it in the web part's template library property if it is not `<site>/Timesheet Templates`.
   - `Pay Period Schedule`, seeded with the 2026 PP 1 to 2027 PP 26 periods. Rerun `provision-timesheets.js` to create and seed it. Add future years as rows in that list.
   - `Pay Rates`, seeded with the 29 staff from `docs/Staff PSL.pdf` (Instructor PSL, the six course rates AP, ASU, NUEC-A Full, NUEC-A Bridging, NUEC-I, NUEC-B, and Medic PSL) and the three hourly admin staff (Admin Rate). Salaried staff have no Admin Rate and don't submit admin timesheets. The timesheet fills each row's rate from the row of the person picked in the name dropdown, matched by name (`Rosie Trinh` in Pay Rates matches `TRINH, ROSIE` in Employees; a nickname in brackets is ignored): Admin Rate, the Medic PSL amount, or the instructor rate for the course type read from the course # (`AP-…`, `ASU-…`, `NUEC-A-…F`, `NUEC-A-…B`, `NUEC-I-…`, `NUEC-B-…`). A course # in any other format can't be submitted. Someone with no rate for a form sees "No pay rate is set up for NAME on this timesheet" and can't submit. Picking another name refills the rate on every entered row. The Instructor and Medic PSL dropdowns list only that person's levels: their course rate amounts, or their Medic PSL. Site Members can read every row (any of them can see everyone's rates); only the accounts group can edit. The **Employee** column is no longer used. Accounts keeps the rates up to date in that list.
3. Add the app to the site, then add the **Timesheet** web part to a page. Its properties are the recipient email, the list title and the template library URL (leave this blank for `<site>/Timesheet Templates`).

## Expense reports list

The Expense Report button uses the `ExpenseReports` list. Create it by pasting `provisioning/provision-expense-reports.js` into the browser console on `https://peakemergency.sharepoint.com` as a site owner (safe to rerun). It sets item-level security (users read and edit only their own reports), gives site Members Contribute and the `Payroll Owners` group Edit. Each user sees only reports they created. The name on the report is picked from the `Employees` list.

## Employees list

The name dropdown on every timesheet and the expense report lists the `Employees` list on the site (formerly `Instructors`): **Title** is the name as `LAST, FIRST`, **InstructorKey** a unique key (`instructor-NN`, saved with expense reports), and **Active** hides people who have left when set to No. Add new staff there, and give them a `Pay Rates` row with the same name.

## Email flow (Power Automate)

`schedule@` is a licensed user mailbox, so the flow's **Office 365 Outlook** connection signs in as `schedule@peakemergencytraining.onmicrosoft.com` and sends as itself; no Send As delegation is needed. The **SharePoint** connections can use any account with Edit on the list.

1. **Trigger:** SharePoint *When an item is created or modified*. Site `https://peakemergency.sharepoint.com`, list `Timesheet Submissions`. In the trigger's **Settings → Trigger conditions** add:
   `@equals(triggerOutputs()?['body/Status/Value'], 'Queued')`
2. **Get attachments:** SharePoint *Get attachments*, same site and list, Id = `ID` from the trigger.
3. **Attachments:** send every attachment (a flow built for 1.0.12.0 already does; it does no harm now that timesheets carry only their own file again). Build steps 3 and 4 like steps 2, 4 and 5 of the expense report flow below: an `Attachments` array variable, an *Apply to each* over `body('Get_attachments')` that gets each file's content and appends `{Name, ContentBytes}` (the whole content object), then:
4. **Send:** Office 365 Outlook *Send an email (V2)*, using the connection signed in as `schedule@`.
   - To: `Email To`; Subject: `Email Subject`; Body: `Email Body` (all from the trigger)
   - Attachments: array input, `variables('Attachments')`
   - Set the attachment in the **classic designer** (turn off *New designer*). The new designer silently saves the attachment content as `null`. Check with **⋯ → Peek code** that `Attachments` is `@variables('Attachments')`.
5. **Mark sent:** SharePoint *Send an HTTP request to SharePoint*. Method `PATCH`, Uri `_api/web/lists/getbytitle('Timesheet Submissions')/items(@{triggerBody()?['ID']})`, Headers `Accept` and `Content-Type` = `application/json;odata=nometadata`, `IF-MATCH` = `*`. Body: `{"Status": "Sent", "StatusDetail": ""}`
6. **Mark failed:** a second *Send an HTTP request to SharePoint* like step 5, with Body `{"Status": "Email failed", "StatusDetail": "Email flow failed: see the flow run history"}`. Open its **⋯ → Configure run after** and tick *has failed*, *has timed out* and *is skipped* on the step 4 action (skipped means step 2 or 3 failed), and set step 5 to run after step 4 *is successful* only.

The flow updates the item, which fires the trigger again, but the trigger condition skips anything not `Queued`.

### Saved timesheets

**Save for later** stores the timesheet as an item with Status `Draft` (the whole form, in Line Items). The person reopens it from **Saved timesheets** at the top of the form; submitting it turns that same item into the submission. The flow ignores drafts because of the `Queued` trigger condition. On an existing site, rerun `provisioning/provision-timesheets.js` once to add the `Draft` status choice.

### More rows and Stat holidays

Pressing Enter on the last row, or Tab at the end of the last row, adds a row on every timesheet. When more rows are filled than the template has, the emailed file gets extra rows inserted above the totals, so it stays one timesheet. The Admin timesheet has a **STAT** Yes/No column (the template's hidden column J); a Yes row is orange on screen and in the emailed file.

### Expense report email flow

A second flow, "Expense report email" (made with *Save As* from "Timesheet email" and created turned off), built the same way on the `ExpenseReports` list. Rerun `provisioning/provision-expense-reports.js` first: it adds the same `Status`, `Status Detail`, `Email To`, `Email Subject` and `Email Body` columns. `Status` has no default, so saved reports stay blank until something sets them to `Queued`.

The web part's **Submit** button saves the report, fills `Expense Report Template.xlsx`, attaches it, fills the email columns and sets `Status` to `Queued`. A submitted report is read-only. Upload `Templates/xlsx/Expense Report Template.xlsx` to the `Timesheet Templates` library, and turn the "Expense report email" flow on. To resend a failed email, accounts set `Status` back to `Queued`.

Rerun `provisioning/provision-expense-reports.js` before deploying version 1.0.10.0: the web part now reads the `Status` column, and listing and opening reports fail (HTTP 400) without it.

The list has item-level security, so the flow's SharePoint connection must be an account in `Payroll Owners` (or a site owner); a Member account only sees its own reports.

Differences from the timesheet flow, step by step:

1. **Trigger:** as step 1 above, list `ExpenseReports`, same trigger condition.
2. **Attachments variable:** *Initialize variable*, Name `Attachments`, Type Array, Value `[]`.
3. **Get attachments:** as step 2 above, list `ExpenseReports`. A report can have several receipts (and later the filled Excel form), so all of them are sent.
4. **Apply to each** over `body('Get_attachments')`, containing:
   - *Get attachment content*: Id = `ID` from the trigger, File Identifier = `items('Apply_to_each')?['Id']`
   - *Append to array variable* `Attachments`, Value (one expression; the classic designer rejects typed JSON mixed with tokens): `addProperty(addProperty(json('{}'), 'Name', items('Apply_to_each')?['DisplayName']), 'ContentBytes', body('Get_attachment_content'))`. Pass the whole content object, not `?['$content']`: *Send an email (V2)* sends a plain string as the file's raw bytes, so the recipient gets base64 text that Excel reports as corrupt.
5. **Send:** as step 4 above, but switch the Attachments field to array input (the **T** icon in the classic designer) and set it to `variables('Attachments')`. Check with **Peek code** that `Attachments` is `@variables('Attachments')`.
6. **Mark sent / Mark failed:** as steps 5 and 6 above, Uri `_api/web/GetList('/Lists/ExpenseReports')/items(@{triggerBody()?['ID']})`. Use the list's URL, not its title, so renaming the list doesn't break the flow (the web part finds the list by URL too, from version 1.0.12.0). Configure *Mark failed* to run after *Send* has failed, timed out or is skipped.

A report with no receipts sends with no attachments.

### Temporary Gmail sender

Since December 2026 the emails are sent from `admin.peakemergency@gmail.com`, because the client's old mail (on Plesk) is being shut down. Two copies of the flows do this, made with *Save As*:

- `Timesheet email (Gmail)` and `Expense report email (Gmail)`: **on**.
- `Timesheet email` and `Expense report email` (the originals, unchanged): **off**.

In each copy only the Send step changed: Office 365 Outlook *Send an email (V2)* became **Gmail → Send email (V2)**, using a Gmail connection signed in as `admin.peakemergency@gmail.com` (the client signs in to Google; nobody else needs the password). To = `Email To`, Subject = `Email Subject`, Body = `Email Body`, Attachments (array input) = `variables('Attachments')`. *Mark Sent* runs after the Gmail step succeeds; *Mark Email failed* after it has failed, is skipped or has timed out. Gmail limits: 35 MB per email, 30 MB per attachment.

**To switch back:** turn each `(Gmail)` flow off, then its original on. Never have a copy and its original on at once, or every email is sent twice. Resend any `Email failed` items by setting `Status` back to `Queued`.

## Updating a template

The web part writes values into fixed cells (see section 6 of the spec and `src/timesheet/definitions.ts`), so a template change must keep the sheet name, the cell positions and the file name.

1. Save the new macro-enabled workbook as `Templates/<Type> Timesheet Template (current).xlsm`.
2. Run `pwsh scripts/Convert-Templates.ps1`. It strips the macros and writes `Templates/xlsx/<Type> Timesheet Template.xlsx`.
3. Run `npm test`. The definitions test fails if headers or formula cells have moved.
4. Replace the file in the `Timesheet Templates` library, keeping the same name. The library holds a fourth file, `Expense Report Template.xlsx`, updated the same way.

## Updating the template logo

Run `powershell -File scripts/Update-TemplateLogo.ps1`. It puts `src/webparts/timesheet/assets/peak-logo.jpg` into the four `Templates/xlsx` files, uncropped, at the logo's aspect ratio. After updating, re-upload the four files in `Templates/xlsx` to the Timesheet Templates library.
