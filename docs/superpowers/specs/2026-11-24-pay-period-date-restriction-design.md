# Pay period date restriction

## Why

Staff can enter line dates outside the pay period they picked, and some do. Payroll then gets timesheets and expense reports with dates that belong to another period.

## Goal

Once a pay period is picked, line dates must fall within From to To, inclusive (for example 12/11/26 to 02/12/26). This applies to timesheets and expense reports.

## Non-goals

- Restricting the pay period dropdown itself. That stays as is.
- Clearing or rewriting dates the user already entered.

## Anti-goals

- Silently losing data. If someone picks the wrong period by mistake, their dates must survive.

## Approaches

1. **Picker limits plus a submit check (picked).** The calendars grey out days outside the period. Submit refuses any out-of-period date, which catches typed and pasted dates and old drafts.
2. **Picker limits only.** Rejected. Typing, pasting and saved drafts get past it, and that is how bad dates arrive today.
3. **Submit check only.** Rejected. Staff still see every day in the calendar, and the request was to disable those days.

The submit check also needs a choice for dates already outside the period when the period changes. The user picked **keep them and block submit**. Clearing them was rejected because a mis-click on the period would wipe dates.

## Design

- **Shared helper:** `inPeriod(iso, from, to)` in `src/timesheet/payPeriods.ts`, comparing `yyyy-mm-dd` strings.
- **Timesheet picker:** the date column in `TimesheetGrid.tsx` passes jSuites `validRange: [from, to]` once a period is picked. The grid gets `from`/`to` props and rebuilds when they change, as it already does for `def` and `rates`.
- **Timesheet submit:** `validate.ts` adds `Row N: date dd/mm/yy is outside the pay period (dd/mm/yy – dd/mm/yy).` to its error list for each line dated outside the period.
- **Expense picker:** line `DateField`s get Fluent `Calendar` `minDate`/`maxDate` from the report's From/To. The calendar's "Today" button respects the same limits.
- **Expense submit:** `validateReport` adds an issue on that line's `date` field when the date is outside From–To. The field shows it in red, like other line errors.

## Builder's calls

- Before a period is picked, calendars allow any date. Submit already requires a period.
- Empty expense line dates stay allowed, as now.
- No live red highlight on timesheet grid cells. The error list names the row. Add a highlight later if staff miss it.
