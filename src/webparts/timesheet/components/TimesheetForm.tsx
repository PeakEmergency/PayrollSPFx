import * as React from 'react';
import { DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton } from '@fluentui/react';
import styles from './TimesheetForm.module.scss';
import TimesheetGrid from './TimesheetGrid';
import logo from '../assets/peak-logo.jpg';
import { computeTotals } from '../../../timesheet/calc';
import { TEMPLATES } from '../../../timesheet/definitions';
import { Line, TimesheetData, TimesheetType } from '../../../timesheet/types';
import { validate } from '../../../timesheet/validate';
import { Draft, SubmitResult } from '../../../services/submit';
import { ddmmyy } from '../../../timesheet/naming';
import { PayPeriod } from '../../../timesheet/payPeriods';
import PayPeriodPicker from './PayPeriodPicker';
import SendCopy from './SendCopy';
import { hasRate, PayRates, rateKey, refillRates } from '../../../timesheet/rates';
import { Employee } from '../../../services/sharepoint';

export interface ITimesheetFormProps {
  emailTo: string;
  getEmployees(): Promise<Employee[]>;
  getPayPeriods(): Promise<PayPeriod[]>;
  /** Every Pay Rates row, keyed by rateKey(name). */
  getPayRates(): Promise<Record<string, PayRates>>;
  /** draftId: the saved timesheet being finished, which becomes the submission. */
  submit(data: TimesheetData, draftId?: number): Promise<SubmitResult>;
  /** Saves to finish later; returns the draft's id (draftId when resaving). */
  saveDraft(data: TimesheetData, draftId?: number): Promise<number>;
  listDrafts(): Promise<Draft[]>;
  /** Shown in place of the timesheet when the Expense Report button is picked. */
  expenseReport: React.ReactNode;
}

const types: TimesheetType[] = ['Admin', 'Instructor', 'Medic'];

// Totals that are counts or hours, not money.
const plainTotals: string[] = ['days', 'adminHours', 'deductions', 'hours'];

const hasEntries = (lines: Line[]): boolean =>
  lines.some((l) => Object.keys(l).some((k) => l[k] !== null && l[k] !== undefined && l[k] !== ''));

const draftLabel = (d: Draft): string =>
  `${d.data.type} – ${d.data.name || 'no name'}${d.data.from ? ` – ${ddmmyy(d.data.from)}` : ''} (saved ${new Date(d.modified).toLocaleDateString('en-CA')})`;

export default function TimesheetForm({ emailTo, getEmployees, getPayPeriods, getPayRates, submit, saveDraft, listDrafts, expenseReport }: ITimesheetFormProps): React.ReactElement {
  const [type, setType] = React.useState<TimesheetType | undefined>();
  // Both forms stay mounted once opened (just hidden), so switching never loses entries.
  const [showExpense, setShowExpense] = React.useState(false);
  const [expenseOpened, setExpenseOpened] = React.useState(false);
  const [pendingType, setPendingType] = React.useState<TimesheetType | undefined>();
  const [name, setName] = React.useState('');
  const [from, setFrom] = React.useState('');
  const [to, setTo] = React.useState('');
  const [periods, setPeriods] = React.useState<PayPeriod[] | undefined>();
  const [periodsError, setPeriodsError] = React.useState('');
  const [employees, setEmployees] = React.useState<Employee[]>([]);
  const [allRates, setAllRates] = React.useState<Record<string, PayRates> | undefined>();
  const [ratesError, setRatesError] = React.useState('');
  const [lines, setLines] = React.useState<Line[]>([]);
  const [gridKey, setGridKey] = React.useState(0);
  const [errors, setErrors] = React.useState<string[]>([]);
  const [sent, setSent] = React.useState('');
  const [submitting, setSubmitting] = React.useState(false);
  const [copyTo, setCopyTo] = React.useState<string | undefined>();
  const [triedSubmit, setTriedSubmit] = React.useState(false);
  const [drafts, setDrafts] = React.useState<Draft[]>([]);
  const [draftId, setDraftId] = React.useState<number | undefined>();
  const [pendingDraft, setPendingDraft] = React.useState<Draft | undefined>();
  const [saving, setSaving] = React.useState(false);

  const refreshDrafts = (): void => {
    listDrafts().then(setDrafts, (err: Error) => setErrors([`Saved timesheets couldn't be loaded: ${err.message}`]));
  };
  React.useEffect(refreshDrafts, []);

  React.useEffect(() => {
    getEmployees().then(setEmployees, (err: Error) => setErrors([`Employees couldn't be loaded: ${err.message}`]));
  }, []);

  React.useEffect(() => {
    getPayPeriods().then(setPeriods, (err: Error) => setPeriodsError(`Pay periods couldn't be loaded: ${err.message}`));
  }, []);

  React.useEffect(() => {
    getPayRates().then(setAllRates, (err: Error) => setRatesError(`Pay rates couldn't be loaded: ${err.message}`));
  }, []);

  const ratesOf = (n: string): PayRates | undefined => (allRates && n ? allRates[rateKey(n)] : undefined);
  const rates = ratesOf(name);
  const ratesLoaded = allRates !== undefined;

  const pickName = (n: string): void => {
    setName(n);
    if (type && hasEntries(lines)) {
      setLines(refillRates(type, lines, ratesOf(n)));
      setGridKey((k) => k + 1);
    }
  };

  const switchTo = (t: TimesheetType): void => {
    setType(t);
    setPendingType(undefined);
    setDraftId(undefined);
    setLines([]);
    setErrors([]);
    setSent('');
    setGridKey((k) => k + 1);
  };

  const pick = (t: TimesheetType): void => {
    setShowExpense(false);
    if (t === type) return;
    if (hasEntries(lines)) setPendingType(t);
    else switchTo(t);
  };

  const openDraft = (d: Draft): void => {
    setPendingDraft(undefined);
    setPendingType(undefined);
    setShowExpense(false);
    setType(d.data.type);
    setName(d.data.name);
    setFrom(d.data.from || '');
    setTo(d.data.to || '');
    setLines(d.data.lines);
    setCopyTo(d.data.copyTo);
    setDraftId(d.id);
    setErrors([]);
    setSent('');
    setTriedSubmit(false);
    setGridKey((k) => k + 1);
  };

  const pickDraft = (d: Draft): void => {
    if (d.id !== draftId && hasEntries(lines)) setPendingDraft(d);
    else openDraft(d);
  };

  const onSave = async (): Promise<void> => {
    if (!type) return;
    setSent('');
    setSaving(true);
    try {
      setDraftId(await saveDraft({ type, name, from: from || null, to: to || null, lines, copyTo }, draftId));
      setErrors([]);
      setSent('Saved. To finish it later, pick it from Saved timesheets.');
      refreshDrafts();
    } catch (err) {
      setErrors([`Couldn't save: ${err instanceof Error ? err.message : String(err)}`]);
    } finally {
      setSaving(false);
    }
  };

  const onSubmit = async (): Promise<void> => {
    if (!type) return;
    const data: TimesheetData = { type, name, from: from || null, to: to || null, lines, copyTo };
    setSent('');
    setTriedSubmit(true);
    const problems = validate(data);
    if (problems.length) {
      setErrors(problems);
      return;
    }
    setErrors([]);
    setSubmitting(true);
    try {
      const result = await submit(data, draftId);
      if (result.ok) {
        setDraftId(undefined);
        refreshDrafts();
        setSent(`Timesheet submitted. It will be emailed to ${emailTo}${copyTo ? ` and ${copyTo.trim()}` : ''} within a few minutes.`);
        setTriedSubmit(false);
        setLines([]);
        setFrom('');
        setTo('');
        setGridKey((k) => k + 1);
      } else {
        setErrors(result.errors);
      }
    } catch (err) {
      setErrors([err instanceof Error ? err.message : String(err)]);
    } finally {
      setSubmitting(false);
    }
  };

  const def = type ? TEMPLATES[type] : undefined;
  const totals = def ? computeTotals(def.type, lines) : {};
  const rateProblem = !def ? '' : ratesError || (ratesLoaded && name && !hasRate(def.type, rates) ? `No pay rate is set up for ${name} on this timesheet. Contact accounts.` : '');

  return (
    <>
    <div className={styles.form}>
      <div className={styles.picker} role="group" aria-label="Form type">
        <DefaultButton
          text="Expense Report"
          toggle
          checked={showExpense}
          onClick={() => {
            setShowExpense(true);
            setExpenseOpened(true);
            setPendingType(undefined);
          }}
        />
        {types.map((t) => (
          <DefaultButton key={t} text={t} toggle checked={t === type && !showExpense} onClick={() => pick(t)} />
        ))}
        {drafts.length > 0 && (
          <Dropdown
            ariaLabel="Saved timesheets"
            placeholder="Saved timesheets"
            selectedKey={showExpense ? null : draftId ?? null}
            options={drafts.map((d) => ({ key: d.id, text: draftLabel(d) }))}
            onChange={(_, o) => o && pickDraft(drafts.find((d) => d.id === o.key)!)}
          />
        )}
      </div>
      {pendingDraft && (
        <div className={styles.confirm} role="alertdialog" aria-live="assertive">
          Opening the saved timesheet replaces the rows you entered.
          <PrimaryButton text="Open" onClick={() => openDraft(pendingDraft)} />
          <DefaultButton text="Cancel" onClick={() => setPendingDraft(undefined)} />
        </div>
      )}

      <div hidden={showExpense}>
      {pendingType && (
        <div className={styles.confirm} role="alertdialog" aria-live="assertive">
          Switching to {pendingType} clears the rows you entered.
          <PrimaryButton text="Switch" onClick={() => switchTo(pendingType)} />
          <DefaultButton text="Cancel" onClick={() => setPendingType(undefined)} />
        </div>
      )}

      {def && (
        <>
          <div className={styles.header}>
            <div className={styles.titleRow}>
              <h1 className={styles.title}>{def.title}</h1>
              <img className={styles.logo} src={logo} alt="Peak Emergency" />
            </div>
            <div className={styles.headerRow}>
              <Dropdown
                className={styles.name}
                ariaLabel="Name"
                placeholder="PICK FROM DROPDOWN"
                selectedKey={name || null}
                options={employees.map((e) => ({ key: e.name, text: e.name }))}
                onChange={(_, o) => o && pickName(String(o.key))}
              />
              <div className={styles.period}>
                <h2 className={styles.periodLabel}>PAY PERIOD</h2>
                <PayPeriodPicker
                  id="pay-period"
                  periods={periods}
                  error={periodsError}
                  from={from}
                  to={to}
                  onChange={(p) => {
                    setFrom(p.from);
                    setTo(p.to);
                  }}
                />
              </div>
            </div>
          </div>

          <div className={styles.grid}>
            <TimesheetGrid key={`${def.type}-${gridKey}`} def={def} lines={lines} rates={rates} from={from} to={to} onChange={setLines} />
          </div>

          <div className={styles.totals}>
            <span className={styles.totalsLabel}>TOTALS</span>
            {def.totals.map(({ key }) => (
              <span key={key}>
                {def.columns.find((c) => c.key === key)!.header}:{' '}
                <strong>{plainTotals.indexOf(key) >= 0 ? totals[key].toFixed(2) : `$${totals[key].toFixed(2)}`}</strong>
              </span>
            ))}
          </div>

          <SendCopy id="send-copy" value={copyTo} showError={triedSubmit} disabled={submitting} onChange={setCopyTo} />
          {rateProblem && <MessageBar messageBarType={MessageBarType.error}>{rateProblem}</MessageBar>}
          <div className={styles.actions}>
            <PrimaryButton text={submitting ? 'Sending…' : 'Submit'} disabled={submitting || saving || !name || !from || !to || !ratesLoaded || !!rateProblem} onClick={onSubmit} />
            <DefaultButton text={saving ? 'Saving…' : 'Save for later'} disabled={submitting || saving} onClick={onSave} />
          </div>
        </>
      )}

      <div aria-live="polite">
        {errors.length > 0 && (
          <div className={styles.errorSummary} role="alert">
            <strong>Can&apos;t submit yet</strong>
            <ul>
              {errors.map((e) => (
                <li key={e}>{e}</li>
              ))}
            </ul>
          </div>
        )}
        {sent && <MessageBar messageBarType={MessageBarType.success}>{sent}</MessageBar>}
      </div>
      </div>
      {expenseOpened && <div hidden={!showExpense}>{expenseReport}</div>}
    </div>
    </>
  );
}
