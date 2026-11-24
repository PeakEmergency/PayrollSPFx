import * as React from 'react';
import { Calendar, Callout, DayOfWeek, DefaultButton, DirectionalHint, ITextField, TextField } from '@fluentui/react';
import { calendarStartDate, fromCalendarDate, parseDateInput, toCalendarDate } from '../domain/dates';
import { inPeriod } from '../../timesheet/payPeriods';
import styles from './ExpenseReport.module.scss';

export interface IDateFieldProps {
  id: string;
  /** 'From'/'To' also pick the range check against otherValue; '' hides the visible label. */
  label: string;
  ariaLabel?: string;
  value: string;
  otherValue?: string;
  disabled: boolean;
  errorMessage?: string;
  /** Pay period limits as DD/MM/YY; ignored unless both parse and min <= max. */
  minDate?: string;
  maxDate?: string;
  onChange: (value: string) => void;
}

const calendarStrings = {
  months: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
  shortMonths: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  days: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  shortDays: ['S', 'M', 'T', 'W', 'T', 'F', 'S'],
  goToToday: 'Today', prevMonthAriaLabel: 'Previous month', nextMonthAriaLabel: 'Next month',
  prevYearAriaLabel: 'Previous year', nextYearAriaLabel: 'Next year', closeButtonAriaLabel: 'Close calendar',
  monthPickerHeaderAriaLabel: '{0}, select to change month', yearPickerHeaderAriaLabel: '{0}, select to change year'
};

export default function DateField(props: IDateFieldProps): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  const [rangeError, setRangeError] = React.useState('');
  const anchor = React.useRef<HTMLDivElement>(null);
  const field = React.useRef<ITextField>(null);
  const minIso = parseDateInput(props.minDate || '');
  const maxIso = parseDateInput(props.maxDate || '');
  const limited = !!minIso && !!maxIso && minIso <= maxIso;
  const todayIso = parseDateInput(fromCalendarDate(new Date()));
  const todayOutside = limited && !!todayIso && !inPeriod(todayIso, minIso!, maxIso!);
  const name = props.label || props.ariaLabel || 'date';
  const close = (): void => { setOpen(false); field.current?.focus(); };
  const choose = (date: Date): void => {
    const raw = fromCalendarDate(date);
    const iso = parseDateInput(raw);
    const other = props.otherValue ? parseDateInput(props.otherValue) : undefined;
    if (iso && other && ((props.label === 'To' && iso < other) || (props.label === 'From' && iso > other))) {
      setRangeError(props.label === 'To'
        ? `The TO date can't be before the FROM date (${props.otherValue}).`
        : `The FROM date can't be after the TO date (${props.otherValue}).`);
      return;
    }
    setRangeError(''); props.onChange(raw); close();
  };
  return <div className={styles.payDate} ref={anchor}>
    {/* Client: looks like the timesheet date cells, a plain cell that opens the calendar on click. Typing still works. */}
    <TextField componentRef={field} id={props.id} label={props.label ? `${props.label}:` : undefined} ariaLabel={props.ariaLabel}
      value={props.value} borderless className={styles.cellInput} disabled={props.disabled} required={!!props.label}
      errorMessage={props.errorMessage} autoComplete="off" aria-haspopup="dialog" aria-expanded={open}
      aria-controls={open ? `${props.id}-calendar` : undefined}
      onChange={(_, value) => { setRangeError(''); props.onChange(value || ''); }}
      onClick={() => { if (!props.disabled) { setRangeError(''); setOpen(true); } }}
      onKeyDown={event => { if (event.altKey && event.key === 'ArrowDown' && !props.disabled) { event.preventDefault(); setOpen(true); } }} />
    <div className={styles.printDate}>{props.label && <strong>{props.label}: </strong>}{props.value || ' '}</div>
    {open && !props.disabled && <Callout target={anchor} role="dialog" ariaLabel={`${name} calendar`}
      id={`${props.id}-calendar`} className={styles.calendarPopup} directionalHint={DirectionalHint.bottomLeftEdge}
      isBeakVisible={false} setInitialFocus calloutMaxWidth={320} onDismiss={() => setOpen(false)}
      onKeyDown={event => { if (event.key === 'Escape') { event.preventDefault(); close(); } }}>
      <Calendar value={calendarStartDate(props.value, props.label === 'To' ? props.otherValue : props.minDate)}
        minDate={limited ? toCalendarDate(props.minDate!) : undefined} maxDate={limited ? toCalendarDate(props.maxDate!) : undefined}
        firstDayOfWeek={DayOfWeek.Sunday} isMonthPickerVisible={false} showGoToToday={false}
        strings={calendarStrings} onSelectDate={choose} navigationIcons={{ leftNavigation: 'ChevronLeft', rightNavigation: 'ChevronRight' }}
        calendarDayProps={{ styles: {
          dayCell: { selectors: { ':first-child:not([aria-selected=true]), :last-child:not([aria-selected=true])': { background: '#f3f3f3' } } },
          daySelected: { background: '#17365d', color: '#fff' },
          dayIsToday: { background: '#dfe6f5', color: '#17365d' }
        } }} />
      <div className={styles.calendarActions}>
        <DefaultButton text="Today" disabled={todayOutside} onClick={() => choose(new Date())} />
        <DefaultButton text="Clear" onClick={() => { props.onChange(''); setRangeError(''); close(); }} />
        <DefaultButton text="Close" ariaLabel="Close calendar" onClick={close} />
      </div>
      {rangeError && <p className={styles.calendarError} role="alert">{rangeError}</p>}
    </Callout>}
  </div>;
}
