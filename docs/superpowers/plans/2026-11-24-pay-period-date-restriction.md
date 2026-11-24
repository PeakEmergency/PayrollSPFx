# Pay Period Date Restriction Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Line dates on timesheets and expense reports must fall within the picked pay period (From to To, inclusive). The calendars grey out other days, and submit refuses out-of-period dates.

**Architecture:** One pure helper, `inPeriod`, in `src/timesheet/payPeriods.ts`. Both validators call it: `validate.ts` for timesheets and `validateReport` for expense reports. The UI limits are calendar options only: jSuites `validRange` in `TimesheetGrid.tsx` and Fluent `minDate`/`maxDate` in `DateField.tsx`.

**Tech Stack:** SPFx 1.24, React, TypeScript, Jspreadsheet CE + jSuites, Fluent UI `Calendar`, Jest via `heft test`.

**Spec:** `docs/superpowers/specs/2026-11-24-pay-period-date-restriction-design.md`

## Global Constraints

- The range is inclusive: a line dated on the From day or the To day is valid.
- Dates are never cleared or rewritten. Out-of-period dates stay and block submit.
- No limit and no check while the period is not set (timesheet `from`/`to` null; expense From/To empty, invalid or reversed).
- Empty expense line dates stay allowed.
- Message formats: the timesheet uses `Row N: date dd/mm/yy is outside the pay period (dd/mm/yy – dd/mm/yy).` The expense line field uses `This date is outside the pay period (dd/mm/yy – dd/mm/yy).` Use an en dash, as `periodLabel` does.
- Jest runs on compiled `lib-commonjs`. Run `npm test` from the repo root. On `EPERM` on `jest-output`, run `rm -rf jest-output` and retry.

## Review Focus

1. **Boundary days:** a line dated exactly From or exactly To passes. Covered by tests in Tasks 1 and 2.
2. **Period not picked yet:** no outside-period error appears alongside "Pick the pay period" errors. Covered by tests in Tasks 1 and 2.
3. **Invalid expense date:** a typed `31/02/26` still gets only the existing "Enter a valid expense date" message, not a second outside-period message. Covered by a test in Task 2.
4. **Draft or period change with old dates:** a date outside the new period stays in the cell and blocks submit. Validation covers it in Tasks 1 and 2; Task 3 checks manually that a period change does not clear grid data.
5. **Today button outside the period** in an expense line calendar: it must not set an out-of-period date. Task 4, manual check.

---

### Task 1: `inPeriod` helper and timesheet submit check

**Files:**
- Modify: `src/timesheet/payPeriods.ts` (add helper)
- Modify: `src/timesheet/validate.ts:25` (after the "date missing" check)
- Test: `src/timesheet/payPeriods.test.ts`, `src/timesheet/validate.test.ts`

**Interfaces:**
- Produces: `export function inPeriod(iso: string, from: string, to: string): boolean`. All three arguments are `yyyy-mm-dd`. It returns `from <= iso && iso <= to`, a plain string compare.
- Consumes: the existing `displayDate(iso)` for `dd/mm/yy`.

- [ ] **Step 1: Write the failing tests**

`payPeriods.test.ts`:
```ts
it('inPeriod is inclusive at both ends', () => {
  expect(inPeriod('2026-11-12', '2026-11-12', '2026-12-02')).toBe(true);
  expect(inPeriod('2026-12-02', '2026-11-12', '2026-12-02')).toBe(true);
  expect(inPeriod('2026-11-11', '2026-11-12', '2026-12-02')).toBe(false);
  expect(inPeriod('2026-12-03', '2026-11-12', '2026-12-02')).toBe(false);
});
```

`validate.test.ts` (`base` period is 2026-10-01 to 2026-10-15):
```ts
it('dates outside the pay period are reported with their row', () => {
  const lines = [{ date: '2026-09-30', days: 1, dayRate: 150 }, { date: '2026-10-01', days: 1, dayRate: 150 },
    { date: '2026-10-15', days: 1, dayRate: 150 }, { date: '2026-10-16', days: 1, dayRate: 150 }];
  const errors = validate({ ...base, lines });
  expect(errors).toContain('Row 1: date 30/09/26 is outside the pay period (01/10/26 – 15/10/26).');
  expect(errors).toContain('Row 4: date 16/10/26 is outside the pay period (01/10/26 – 15/10/26).');
  expect(errors.filter((e) => /^Row [23]:/.test(e))).toEqual([]);
});

it('no outside-period error while the period is not picked', () => {
  const lines = [{ date: '2026-09-30', days: 1, dayRate: 150 }];
  expect(validate({ ...base, from: null, to: null, lines }).filter((e) => e.indexOf('outside') >= 0)).toEqual([]);
});
```

- [ ] **Step 2: Run `npm test`.** Expected: FAIL. `inPeriod` is not exported, and the outside-period messages are missing.

- [ ] **Step 3: Implement.** Add `inPeriod` to `payPeriods.ts`. In `validate.ts`, after the date-missing check, add the error only when the date is valid, `data.from` and `data.to` are both set, and `!inPeriod(date, data.from, data.to)`. Format the message with `displayDate`.

- [ ] **Step 4: Run `npm test`.** Expected: PASS, with no other tests broken.

- [ ] **Step 5: Commit** (include the spec and this plan):
```bash
git add docs/superpowers/specs/2026-11-24-pay-period-date-restriction-design.md docs/superpowers/plans/2026-11-24-pay-period-date-restriction.md src/timesheet/payPeriods.ts src/timesheet/payPeriods.test.ts src/timesheet/validate.ts src/timesheet/validate.test.ts
git commit -m "feat: timesheet submit rejects dates outside the pay period"
```

### Task 2: Expense report submit check

**Files:**
- Modify: `src/expenseReport/domain/report.ts:42` (the line loop in `validateReport`)
- Test: `src/expenseReport/domain.test.ts` (`describe('save validation')`)

**Interfaces:**
- Consumes: `inPeriod` from Task 1 (`../../timesheet/payPeriods`) and the existing `parseDateInput`.
- Produces: a `ValidationIssue` `{ field: 'lines.<index>.date', message }`. `ExpenseTable` already shows it on that line's `DateField`.

- [ ] **Step 1: Write the failing test.** Use the file's existing `validHeader()` and set `fromDate: '12/11/26'`, `toDate: '02/12/26'`:
```ts
it('rejects expense dates outside the pay period, inclusive, and only for valid dates and periods', () => {
  const report = { ...validHeader(), fromDate: '12/11/26', toDate: '02/12/26' };
  const dated = (dates: string[]) => ({ ...report, lines: report.lines.map((l, i) => ({ ...l, date: dates[i] || '' })) });
  const outside = 'This date is outside the pay period (12/11/26 – 02/12/26).';
  const issues = validateReport(dated(['11/11/26', '12/11/26', '02/12/26', '03/12/26', '31/02/26']));
  expect(issues).toContainEqual({ field: 'lines.0.date', message: outside });
  expect(issues).toContainEqual({ field: 'lines.3.date', message: outside });
  expect(issues.filter(i => i.field === 'lines.1.date' || i.field === 'lines.2.date')).toEqual([]);
  expect(issues.filter(i => i.field === 'lines.4.date').map(i => i.message)).toEqual(['Enter a valid expense date (DD/MM/YY) or leave it empty.']);
  expect(validateReport({ ...dated(['11/11/26']), toDate: '' }).some(i => i.message === outside)).toBe(false);
});
```

- [ ] **Step 2: Run `npm test`.** Expected: FAIL, because `lines.0.date` has no issue.

- [ ] **Step 3: Implement.** In the line loop, when the line date parses, `from` and `to` are valid, `from <= to`, and `!inPeriod(date, from, to)`, push the issue. Format the message from `report.fromDate.trim()` and `report.toDate.trim()`. Make it an `else if` on the existing invalid-date check, so a line gets only one date message.

- [ ] **Step 4: Run `npm test`.** Expected: PASS.

- [ ] **Step 5: Commit**
```bash
git add src/expenseReport/domain/report.ts src/expenseReport/domain.test.ts
git commit -m "feat: expense report submit rejects dates outside the pay period"
```

### Task 3: Timesheet calendar greys out days outside the period

**Files:**
- Modify: `src/webparts/timesheet/components/TimesheetGrid.tsx` (props, `toColumn` date case, effect deps)
- Modify: `src/webparts/timesheet/components/TimesheetForm.tsx:269` (pass `from`/`to`)

**Interfaces:**
- `ITimesheetGridProps` gains `from: string; to: string`. Both are `yyyy-mm-dd`, or `''` when no period is picked. `TimesheetForm` already holds both as state.
- `toColumn(c, allowed?, range?: [string, string])`: the date case adds `validRange: range` to the jSuites options. Omit `validRange` when either value is `''`. jSuites compares `yyyy-mm-dd` strings (`Component.now(date, true)`), so plain From/To works inclusively.

- [ ] **Step 1: Implement.** Thread `from`/`to` through, and add `from, to` to the `useEffect` dependency list next to `def, rates`. The effect reseeds from `lines`, which the parent keeps current through `onChange`, the same as on a `rates` change.

- [ ] **Step 2: Run `npm test`.** Expected: PASS (type-checks the change; no UI tests exist).

- [ ] **Step 3: Manual check in `npm start` workbench**
  - Pick a period. The date cell calendar greys out days before From and after To, and From and To themselves are selectable.
  - Enter two rows, then change the period. Both rows keep all their values, and the calendar now limits to the new period.
  - Submit with a row from the old period. It is blocked with the Task 1 message.

- [ ] **Step 4: Commit**
```bash
git add src/webparts/timesheet/components/TimesheetGrid.tsx src/webparts/timesheet/components/TimesheetForm.tsx
git commit -m "feat: timesheet date picker only offers days in the pay period"
```

### Task 4: Expense line calendar greys out days outside the period

**Files:**
- Modify: `src/expenseReport/components/DateField.tsx`
- Modify: `src/expenseReport/components/ExpenseTable.tsx:21` (line `DateField`s only, not the From/To pickers)

**Interfaces:**
- `IDateFieldProps` gains `minDate?: string; maxDate?: string` as raw `dd/mm/yy`, the same format as `value`. `ExpenseTable` passes `report.fromDate` and `report.toDate`.
- `DateField` converts them with the existing `toCalendarDate`. When both convert and min <= max, it passes them to Fluent `Calendar` as `minDate`/`maxDate`; otherwise it passes neither.

- [ ] **Step 1: Implement.**
  - When limits are set, disable the "Today" button if today falls outside them.
  - The calendar opens on the line's value, or else on `minDate`. Pass `minDate` as the `other` argument of `calendarStartDate`.

- [ ] **Step 2: Run `npm test`.** Expected: PASS.

- [ ] **Step 3: Manual check in the workbench (Expense Report button)**
  - Pick a period. A line's date calendar opens on the From month and greys out days outside From to To, inclusive.
  - When today is outside the period, Today is disabled.
  - Type an out-of-period date and submit. That line shows the Task 2 message in red, and the date is kept.

- [ ] **Step 4: Commit**
```bash
git add src/expenseReport/components/DateField.tsx src/expenseReport/components/ExpenseTable.tsx
git commit -m "feat: expense date picker only offers days in the pay period"
```
