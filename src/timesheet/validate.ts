import { TEMPLATES } from './definitions';
import { TimesheetData } from './types';
import { normalizeDate, parseTime } from './values';
import { COURSE_EXAMPLES, courseType } from './rates';
import { copyProblem } from '../services/copyTo';
import { displayDate, inPeriod } from './payPeriods';

const has = (v: unknown): boolean => v !== null && v !== undefined && String(v).trim() !== '';

/** Returns user-facing messages; [] means the timesheet can be submitted. */
export function validate(data: TimesheetData): string[] {
  const errors: string[] = [];
  const def = TEMPLATES[data.type];
  const inputs = def.columns.filter((c) => c.kind !== 'computed');

  if (!data.name.trim()) errors.push('Pick your name.');
  if (!data.from) errors.push('Pick the pay period From date.');
  if (!data.to) errors.push('Pick the pay period To date.');
  if (data.from && data.to && data.to < data.from) errors.push("The To date can't be before the From date.");

  let entered = 0;
  data.lines.forEach((line, i) => {
    if (!inputs.some((c) => has(line[c.key]))) return;
    entered++;
    const row = i + 1;
    const date = normalizeDate(String(line.date ?? ''));
    if (!date) errors.push(`Row ${row}: date missing.`);
    else if (data.from && data.to && !inPeriod(date, data.from, data.to)) {
      errors.push(`Row ${row}: date ${displayDate(date)} is outside the pay period (${displayDate(data.from)} – ${displayDate(data.to)}).`);
    }
    const times: Record<string, string | null> = {};
    inputs
      .filter((c) => c.kind === 'time' && has(line[c.key]))
      .forEach((c) => {
        const raw = String(line[c.key]);
        times[c.key] = parseTime(raw);
        if (!times[c.key]) errors.push(`Row ${row}: "${raw}" is not a valid time.`);
      });
    inputs
      .filter((c) => c.kind === 'number' && has(line[c.key]) && isNaN(Number(line[c.key])))
      .forEach((c) => errors.push(`Row ${row}: "${line[c.key]}" is not a valid number.`));
    if (data.type !== 'Admin' && has(line.dayRate) && !has(line.days)) errors.push(`Row ${row}: days missing.`);
    if (data.type === 'Instructor') {
      if (has(line.course) && !courseType(String(line.course))) {
        errors.push(`Row ${row}: course # "${line.course}" doesn't match a course type. Use the course # from the course title, for example ${COURSE_EXAMPLES}.`);
      } else if (has(line.dayRate) && !has(line.course)) errors.push(`Row ${row}: course # missing.`);
    }
    if (data.type === 'Admin' && times.start && times.end && times.end < times.start) {
      errors.push(`Row ${row}: end time is before start time.`);
    }
  });
  if (entered === 0) errors.push('Enter at least one row.');
  const copy = copyProblem(data.copyTo);
  if (copy) errors.push(copy);

  return errors;
}
