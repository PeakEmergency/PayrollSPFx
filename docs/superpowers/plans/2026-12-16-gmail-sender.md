# Temporary Gmail Sender Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Send timesheet and expense report emails from `admin.peakemergency@gmail.com` while the `schedule@` mailbox is down, with a two-toggle way back.

**Architecture:** No web part change. Copy each Power Automate flow with *Save As*, swap only the Send step to the Gmail connector, turn the originals off and the copies on. Document it in the README.

**Tech Stack:** Power Automate (classic designer), Gmail connector, SharePoint connector.

**Spec:** `docs/superpowers/specs/2026-12-16-gmail-sender-design.md`

## Global Constraints

- Sender: `admin.peakemergency@gmail.com`, via a Gmail connection signed in as that account.
- Copy flow names: `Timesheet email (Gmail)` and `Expense report email (Gmail)`.
- Never have an original and its copy turned on at the same time: turn the original **off** before turning the copy **on**.
- Do not edit or delete the original flows.
- Use the **classic designer** (turn off *New designer*) for the Send step; the new designer has saved attachment content as `null` before.
- Gmail limits: 35 MB per mail, 30 MB per attachment.

## Review Focus

1. Attachment arrives as a working .xlsx, not base64 text: Excel opens it without a repair prompt. (Tasks 2 and 3, test step.)
2. "Send me a copy" ticked (`Email To` = `a;b`): both addresses receive the email. (Task 2, test step.)
3. Expense report with several receipts: every receipt plus the filled form arrives. (Task 3, test step.)
4. Send failure: item goes to `Email failed`, not stuck at `Queued`. (Tasks 2 and 3: Mark failed run-after points at the new Send step.)
5. No duplicate emails: only one flow per list is on. (Tasks 2 and 3, switch step.)

---

### Task 1: Rule out an expired Outlook connection

**Files:** none.

- [ ] **Step 1:** Power Automate → **Data → Connections**. Find the **Office 365 Outlook** connection for `schedule@peakemergencytraining.onmicrosoft.com`.
- [ ] **Step 2:** If it shows *Fix connection* or an error, try to sign in again as `schedule@`. If that works, resend a failed item (set `Status` back to `Queued`) and check that it arrives. If it arrives, **stop: the plan is done**.
- [ ] **Step 3:** If signing in fails (mailbox blocked, unlicensed, password unknown) or the connection looks fine but sends still fail, note the error from the last failed run's Send step and go on to Task 2.

### Task 2: Timesheet email (Gmail)

**Files:** none (Power Automate only).

- [ ] **Step 1: Gmail connection.** **Data → Connections → New connection → Gmail**, sign in as `admin.peakemergency@gmail.com`, allow the requested access.
- [ ] **Step 2: Copy.** Open "Timesheet email" → **Save As** → name `Timesheet email (Gmail)`. The copy is created turned off.
- [ ] **Step 3: New Send step.** In the copy (classic designer), add **Gmail → Send email (V2)** right after the attachments loop, using the Gmail connection:
  - To: `Email To`; Subject: `Email Subject`; Body: `Email Body` (all from the trigger). If the action has an *Is HTML* option (under advanced options), set it to Yes.
  - Attachments: switch to array input and set `variables('Attachments')`. If the designer won't accept it, use `@{variables('Attachments')}` via **Peek code**.
- [ ] **Step 4: Rewire.** *Mark sent* → **Configure run after**: the Gmail Send step *is successful* only. *Mark failed* → run after the Gmail Send step *has failed*, *has timed out*, *is skipped*. Then delete the Outlook *Send an email (V2)* step. Save; the flow must save **without** a disabled-flow warning.
- [ ] **Step 5: Switch.** Turn "Timesheet email" **off**, then `Timesheet email (Gmail)` **on**.
- [ ] **Step 6: Test.** Submit one test timesheet with "send me a copy" ticked. Expected: the item goes to `Sent`; both addresses receive an email from `admin.peakemergency@gmail.com`; the .xlsx opens in Excel with totals and no repair prompt.
- [ ] **Step 7: If the attachment is broken** (base64 text or Excel says corrupt): change the *Append to array variable* value to
  `addProperty(addProperty(json('{}'), 'Name', items('Apply_to_each')?['DisplayName']), 'ContentBytes', body('Get_attachment_content')?['$content'])`, set the item back to `Queued` and retest. If it's still broken, check the Gmail action's attachment property names in **Peek code** and match them.
- [ ] **Step 8: If only one recipient got it**, set To to `replace(triggerBody()?['EmailTo'], ';', ',')` and retest.

### Task 3: Expense report email (Gmail)

**Files:** none (Power Automate only).

**Interfaces:**
- Consumes: the Gmail connection from Task 2, and whatever attachment expression and To expression worked in Task 2 steps 7 and 8.

- [ ] **Step 1:** **Save As** "Expense report email" → `Expense report email (Gmail)`.
- [ ] **Step 2:** Repeat Task 2 steps 3 and 4 in the copy, using the attachment and To forms that worked in Task 2.
- [ ] **Step 3:** Turn "Expense report email" **off**, then `Expense report email (Gmail)` **on**.
- [ ] **Step 4: Test.** Submit one test expense report with two receipts. Expected: the item goes to `Sent`; one email from `admin.peakemergency@gmail.com` with both receipts and the filled Expense Report .xlsx, all of which open.

### Task 4: README

**Files:**
- Modify: `README.md` (new subsection at the end of "## Email flow (Power Automate)", before "## Updating a template")

- [ ] **Step 1:** Add `### Temporary Gmail sender` describing: why (`schedule@` down since 2026-12); the two `(Gmail)` copies and which flows are on; the Gmail connection account; the attachment and To expressions that worked in Tasks 2 and 3; **how to switch back**: turn each `(Gmail)` flow off, then its original on, then resend any `Email failed` items by setting `Status` to `Queued`.
- [ ] **Step 2:** Update line 11 of the README (sender) to mention the temporary Gmail sender.
- [ ] **Step 3: Commit.**

```bash
git add README.md
git commit -m "docs: temporary Gmail sender for email flows"
```
