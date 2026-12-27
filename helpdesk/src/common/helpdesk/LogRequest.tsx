import * as React from 'react';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { TextField } from '@fluentui/react/lib/TextField';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import styles from './Helpdesk.module.scss';
import { isAudioVisual, PRIORITIES, type IFormChoices, type ISite, type ITeam } from '../services/ISupportHubService';
import type { IHelpdeskService, IPerson } from '../services/HelpdeskService';
import { PeopleField } from '../components/PeopleField';
import { renderCaret, toOptions } from './shared';

export interface ILogRequestProps {
  service: IHelpdeskService;
  team: ITeam;
  /** The sites the user can log requests for. */
  sites: ISite[];
  /** The one they are looking at, if they have chosen one. */
  site?: string;
  onCancel: () => void;
  onLogged: (id: number) => void;
}

const EMPTY = { cc: [] as string[], location: '', category: '', equipment: '', priority: 'Normal', subject: '', description: '' };

/** For staff to log a request for someone who phoned or asked in person. */
export const LogRequest: React.FC<ILogRequestProps> = ({ service, team, sites, site: chosen, onCancel, onLogged }) => {
  const [site, setSite] = React.useState(sites.length === 1 ? sites[0].key : chosen);
  const [choices, setChoices] = React.useState<IFormChoices>();
  const [answers, setAnswers] = React.useState(EMPTY);
  const [person, setPerson] = React.useState<IPerson>();
  const [query, setQuery] = React.useState('');
  const [found, setFound] = React.useState<IPerson[]>();
  const [showRequired, setShowRequired] = React.useState(false);
  const [saving, setSaving] = React.useState(false);
  const [error, setError] = React.useState('');

  React.useEffect(() => {
    if (person || query.trim().length < 2) {
      setFound(undefined);
      return undefined;
    }
    let current: boolean = true;
    const timer: number = window.setTimeout(() => {
      service.searchPeople(query.trim()).then(people => { if (current) { setFound(people); } }, () => { if (current) { setFound([]); } });
    }, 300);
    return () => { current = false; window.clearTimeout(timer); };
  }, [service, query, person]);

  React.useEffect(() => {
    if (site === undefined) {
      return undefined;
    }
    let current: boolean = true;
    setChoices(undefined);
    service.getFormChoices(team.key, site).then(loaded => { if (current) { setChoices(loaded); } }, () => undefined);
    return () => { current = false; };
  }, [service, team.key, site]);

  const update = (change: Partial<typeof EMPTY>): void => setAnswers(previous => ({ ...previous, ...change }));
  const missing = (value: string): string | undefined => showRequired && !value.trim() ? 'This field is required.' : undefined;
  const needsEquipment: boolean = team.key === 'it' && isAudioVisual(answers.category);

  const save = async (): Promise<void> => {
    const { location, category, subject, description, equipment } = answers;
    if (!person || site === undefined || ![location, category, subject, description].every(a => a.trim()) || (needsEquipment && !equipment)) {
      setShowRequired(true);
      return;
    }
    setSaving(true);
    setError('');
    try {
      onLogged(await service.logRequest(team.key, person, { ...answers, site, name: person.name, email: person.email, attachments: [] }));
    } catch {
      setError('The request couldn’t be saved. Try again.');
      setSaving(false);
    }
  };

  return (
    <form className={styles.logForm} noValidate onSubmit={event => { event.preventDefault(); save().catch(() => undefined); }}>
      <h2>Log a request</h2>
      <p className={styles.muted}>For someone who phoned or asked in person. They get an email, and can follow it in the panel.</p>
      {person
        ? <div>
            <div className={styles.fieldLabel}>Who is it for?</div>
            <div className={styles.chosenPerson}>{person.name} ({person.email})
              <button type="button" className={styles.linkButton} disabled={saving} onClick={() => { setPerson(undefined); setQuery(''); }}>Change</button>
            </div>
          </div>
        : <div>
            <TextField label="Who is it for?" required placeholder="Type a name" autoComplete="off" value={query}
              errorMessage={showRequired ? 'Choose a person from the list.' : undefined} onChange={(_, value) => setQuery(value || '')} />
            {found && (
              <ul className={styles.people}>
                {found.length === 0 && <li className={styles.muted}>Nobody found.</li>}
                {found.map(p => <li key={p.key}><button type="button" onClick={() => setPerson(p)}>{p.name}<span>{p.email}</span></button></li>)}
              </ul>
            )}
          </div>}
      {sites.length > 1 && (
        <Dropdown label="Site" required placeholder="Choose a site" options={sites.map(s => ({ key: `site-${s.key}`, text: s.name }))}
          selectedKey={site === undefined ? null : `site-${site}`} disabled={saving} onRenderCaretDown={renderCaret}
          errorMessage={showRequired && site === undefined ? 'This field is required.' : undefined}
          onChange={(_, option) => { if (option) { setSite(String(option.key).substring(5)); update({ category: '', equipment: '' }); } }} />
      )}
      <TextField label="Classroom, office or location" required maxLength={100} value={answers.location} disabled={saving}
        errorMessage={missing(answers.location)} onChange={(_, value) => update({ location: value || '' })} />
      <Dropdown label="Category" required placeholder={choices ? 'Choose a category' : site === undefined ? 'Choose a site first' : 'Loading…'} options={toOptions(choices?.categories || [])} selectedKey={answers.category || null}
        disabled={saving || !choices} errorMessage={missing(answers.category)} onRenderCaretDown={renderCaret}
        onChange={(_, option) => option && update({ category: option.text, equipment: '' })} />
      {needsEquipment && (
        <Dropdown label="Equipment" required placeholder="Choose the equipment" options={toOptions(choices?.equipment || [])} selectedKey={answers.equipment || null}
          disabled={saving} errorMessage={missing(answers.equipment)} onRenderCaretDown={renderCaret}
          onChange={(_, option) => option && update({ equipment: option.text })} />
      )}
      <Dropdown label="Priority" options={toOptions(PRIORITIES)} selectedKey={answers.priority} disabled={saving} onRenderCaretDown={renderCaret}
        onChange={(_, option) => option && update({ priority: option.text })} />
      <TextField label="Subject" required maxLength={150} value={answers.subject} disabled={saving}
        errorMessage={missing(answers.subject)} onChange={(_, value) => update({ subject: value || '' })} />
      <TextField label="What’s the problem?" required multiline rows={4} resizable={false} value={answers.description} disabled={saving}
        errorMessage={missing(answers.description)} onChange={(_, value) => update({ description: value || '' })} />
      <PeopleField service={service} label="Copy in (optional)" value={answers.cc} exclude={person ? [person.email] : []} disabled={saving} onChange={cc => update({ cc })} />
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <div className={styles.formButtons}>
        <PrimaryButton type="submit" text={saving ? 'Saving…' : 'Log request'} disabled={saving} />
        <DefaultButton text="Cancel" disabled={saving} onClick={onCancel} />
      </div>
    </form>
  );
};
