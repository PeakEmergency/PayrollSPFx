# Temporary Gmail sender for timesheet and expense report emails

## Intent

The `schedule@peakemergencytraining.onmicrosoft.com` mailbox isn't working, so the two Power Automate flows can't send. Until it is fixed (duration unknown), send both emails from `admin.peakemergency@gmail.com`, and make switching back easy.

## Goals

- Timesheets and expense reports are emailed from `admin.peakemergency@gmail.com`, with the same recipients, subject, body and attachments as today.
- Switching back to `schedule@` is turning flows off and on, with no rebuilding.

## Non-goals

- No web part change, build or deployment. The web part only queues items; it never sends mail.
- Not fixing the `schedule@` mailbox itself.

## Anti-goals

- Duplicate emails (original and copy flow both on).
- Corrupt attachments (base64 text instead of a working .xlsx).

## Constraints

- Microsoft's Gmail connector page lists SharePoint among the services a consumer @gmail.com account may share a flow with, so no Google app registration is needed. The flow is saved disabled if it uses a service that isn't on that list.
- Gmail connector limits: 35 MB mail, 30 MB per attachment, about 900 sends a day. Fine for this volume.
- The Gmail *Send email (V2)* attachment fields are Name, Content (bytes) and an optional Content-Type. The Outlook flow passes the whole content object as `ContentBytes`; Gmail may want `body('Get_attachment_content')?['$content']` or a different property name.
- `Email To` can hold two addresses separated by `;` (the "send me a copy" option). The Gmail connector may need commas.

## Approaches

- **A. Copy each flow, switch which one is on (picked).** *Save As* on "Timesheet email" and "Expense report email" to make "… (Gmail)" copies, swap only the Send step, turn the originals off and the copies on. Going back is two toggles, and the known-good flows stay as they are. Risk: double sends if both are on.
- B. Edit the Send step in the existing flows. Fewer flows, but switching back means rebuilding the Outlook attachment setup, which needs the classic designer and has broken before.
- C. A switch inside each flow (condition on a variable). More than a temporary change needs.

## Design

1. First check whether the cause is just an expired Office 365 Outlook connection (Power Automate → Connections). If signing in again fixes it, stop here.
2. Create a Gmail connection signed in as `admin.peakemergency@gmail.com`.
3. For each flow: *Save As* "… (Gmail)", which is created turned off. In the copy, replace *Send an email (V2)* (Outlook) with Gmail *Send email (V2)*: To = `Email To`, Subject = `Email Subject`, Body = `Email Body` (HTML), Attachments = `variables('Attachments')`, mapped to the Gmail attachment shape. Point *Mark sent* and *Mark failed* run-after at the new Send step.
4. Turn the original off, then the copy on.
5. Test with one timesheet with "send me a copy" ticked, and one expense report with a receipt. Check that both arrive from the Gmail address, the .xlsx opens, and both recipients get the email. Fix the attachment mapping or recipient separator if not.
6. README: a short "Temporary Gmail sender" section with the above and how to switch back.

## Left to the builder

- Exact attachment expression and recipient separator, decided by the test in step 5.
