import * as React from 'react';
import { TextField } from '@fluentui/react/lib/TextField';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogType } from '@fluentui/react/lib/Dialog';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import styles from './SupportHub.module.scss';
import { Icon } from './Icons';
import { Suggestions } from './HelpSearch';
import { PeopleField } from './PeopleField';
import {
  isAudioVisual, PRIORITIES, type IFormChoices, type IPerson, type ISavedRequest, type ISite, type ISupportHubService, type ISupportRequest, type ITeam
} from '../services/ISupportHubService';
import { readStored, store } from '../services/unread';
import { formatSize, MAX_TOTAL_BYTES, readAttachment, totalSize, type IAttachment } from '../services/attachments';

export interface IRequestFormProps {
  service: ISupportHubService;
  userName: string;
  userEmail: string;
  team: ITeam;
  /** Whether to ask which site it's for. */
  manySites: boolean;
  /** Optional link to the team's website. */
  websiteUrl?: string;
  requestsLabel: string;
  trackRequests: boolean;
  onBack: () => void;
}

type Answers = Omit<ISupportRequest, 'name' | 'email' | 'site' | 'attachments'>;

const EMPTY: Answers = { cc: [], location: '', category: '', equipment: '', priority: 'Normal', subject: '', description: '' };
/** The site someone chose last time, which is usually the one they want again. */
const LAST_SITE_KEY: string = 'support-hub-site';
const REQUIRED_MESSAGE: string = 'This field is required.';
const toOptions = (values: string[]): { key: string; text: string }[] => values.map(v => ({ key: v, text: v }));
const renderCaret = (): React.ReactElement => <Icon name="down" size={16} />;

export const RequestForm: React.FC<IRequestFormProps> = ({ service, userName, userEmail, team, manySites, websiteUrl, requestsLabel, trackRequests, onBack }) => {
  const [answers, setAnswers] = React.useState<Answers>(EMPTY);
  const [attachments, setAttachments] = React.useState<IAttachment[]>([]);
  const [fileError, setFileError] = React.useState('');
  const [readingFiles, setReadingFiles] = React.useState(false);
  const [askEquipment, setAskEquipment] = React.useState(false);
  const [status, setStatus] = React.useState<'editing' | 'sending' | 'sent'>('editing');
  const [error, setError] = React.useState('');
  // Set once the request is in the list, so a retry only resends the email.
  const [saved, setSaved] = React.useState<ISavedRequest>();
  const [forSomeone, setForSomeone] = React.useState(false);
  const [person, setPerson] = React.useState<IPerson>();
  const [addCc, setAddCc] = React.useState(false);
  const [emailed, setEmailed] = React.useState(true);
  const [showRequired, setShowRequired] = React.useState(false);
  const [choices, setChoices] = React.useState<IFormChoices>();
  const [sites, setSites] = React.useState<ISite[]>();
  const [site, setSite] = React.useState<ISite>();
  React.useEffect(() => {
    let current: boolean = true;
    service.getMySites(team.key).then(mine => {
      if (current) {
        const last: string | undefined = readStored<{ key: string }>(() => localStorage, LAST_SITE_KEY)?.key;
        setSites(mine);
        setSite(mine.length === 1 ? mine[0] : mine.filter(s => s.key === last)[0]);
      }
    }, () => { if (current) { setError('Your sites couldn’t be loaded. Close the panel and try again.'); } });
    return () => { current = false; };
  }, [service, team.key]);
  React.useEffect(() => {
    if (!site) {
      return undefined;
    }
    let current: boolean = true;
    setChoices(undefined);
    service.getFormChoices(team.key, site.key).then(loaded => { if (current) { setChoices(loaded); } }, () => undefined);
    return () => { current = false; };
  }, [service, team.key, site]);
  const fileInput = React.useRef<HTMLInputElement>(null);

  const sending: boolean = status === 'sending';
  const locked: boolean = sending || !!saved;
  const needsEquipment: boolean = isAudioVisual(answers.category);
  const update = (change: Partial<Answers>): void => setAnswers(previous => ({ ...previous, ...change }));
  const missing = (value: string): string | undefined => showRequired && !value.trim() ? REQUIRED_MESSAGE : undefined;

  const chooseCategory = (category: string): void => {
    update({ category, equipment: '' });
    setAskEquipment(isAudioVisual(category));
  };

  const addFiles = async (files: File[]): Promise<void> => {
    setReadingFiles(true);
    const next: IAttachment[] = [...attachments];
    const rejected: string[] = [];
    for (const file of files) {
      try {
        const attachment: IAttachment = await readAttachment(file);
        if (totalSize(next) + attachment.size > MAX_TOTAL_BYTES) {
          rejected.push(file.name);
        } else {
          next.push(attachment);
        }
      } catch {
        rejected.push(file.name);
      }
    }
    setAttachments(next);
    setFileError(rejected.length ? `Couldn’t add ${rejected.join(', ')}. Attachments can total up to ${formatSize(MAX_TOTAL_BYTES)}.` : '');
    setReadingFiles(false);
  };

  const send = async (): Promise<void> => {
    const { location, category, equipment, subject, description } = answers;
    if (!site || (forSomeone && !person) || ![location, category, subject, description].every(a => a.trim()) || (needsEquipment && !equipment)) {
      setShowRequired(true);
      return;
    }
    setStatus('sending');
    setError('');
    let stored: ISavedRequest | undefined = saved;
    const request: ISupportRequest = { ...answers, site: site.key, name: userName, email: userEmail, attachments };
    if (forSomeone && person) {
      request.onBehalfOf = person;
      request.cc = answers.cc.filter(address => address !== person.email.toLowerCase()).concat(userEmail);
    }
    if (manySites) {
      store(() => localStorage, LAST_SITE_KEY, { key: site.key });
    }
    try {
      if (trackRequests && !stored) {
        stored = await service.saveRequest(team.key, request);
        setSaved(stored);
      }
      setEmailed(await service.sendSupportRequest(team.key, request, stored?.id));
      setStatus('sent');
    } catch {
      setStatus('editing');
      if (stored) {
        setError(`Request #${stored.id} was saved, but the email to ${team.sentenceName} couldn’t be sent. Try sending it again.`);
      } else if (trackRequests) {
        setError('Your request couldn’t be saved. Your answers are still here, so you can try again.');
      } else {
        setError(`The email to ${team.sentenceName} couldn’t be sent. Your answers are still here, so you can try again.`);
      }
    }
  };

  if (status === 'sent') {
    return (
      <div className={styles.sent} role="status">
        <span className={styles.sentIcon}><Icon name="check" size={32} /></span>
        <h2 className={styles.title}>Request sent</h2>
        <p className={styles.intro}>{emailed ? `${team.name} has been emailed. A copy is in your Sent Items.` : `${team.name} has your request.`}
          {saved && (person
            ? ` The reference is ${team.name} #${saved.id}. ${person.name} can follow it in ${requestsLabel}, and you’re copied in on the emails.`
            : ` Your reference is ${team.name} #${saved.id}. Follow it in ${requestsLabel}.`)}</p>
        {saved && !saved.attachmentsSaved && (
          <p className={styles.fieldHint}>Some attachments couldn’t be added to the tracked request, but they are all in the email.</p>
        )}
        <DefaultButton text="Back to home" onClick={onBack} />
      </div>
    );
  }

  return (
    <form className={styles.form} noValidate onSubmit={event => { event.preventDefault(); send().catch(() => undefined); }}>
      <button type="button" className={styles.back} onClick={onBack}><Icon name="back" size={16} /> Back</button>
      <h2 className={styles.title}>{team.name}</h2>
      <p className={styles.intro}>This will be emailed to {team.sentenceName} from {userEmail}</p>
      {websiteUrl && (
        <a className={styles.websiteLink} href={websiteUrl} target="_blank" rel="noopener noreferrer">
          Log in to the {team.name} website <Icon name="external" size={16} />
        </a>
      )}

      {forSomeone
        ? <div>
            <PeopleField service={service} label="Who is it for?" limit={1} value={person ? [person.email.toLowerCase()] : []} exclude={[userEmail]} disabled={locked} autoFocus
              errorMessage={showRequired && !person ? 'Choose a person from the list.' : undefined} onChange={(_, people) => setPerson(people[0])} />
            <p className={styles.fieldHint}>They’ll own the request and see it in their panel. You’ll be copied in on the emails.</p>
            <div className={styles.addCc}><button type="button" className={styles.linkButton} disabled={locked} onClick={() => { setForSomeone(false); setPerson(undefined); }}>It’s for me</button></div>
          </div>
        : <div>
            <div className={styles.fieldLabel}>Request for</div>
            <div className={styles.addCc}>{userName} (you) <button type="button" className={styles.linkButton} disabled={locked} onClick={() => setForSomeone(true)}>Raise for someone else</button></div>
          </div>}
      {addCc
        ? <PeopleField service={service} value={answers.cc} exclude={[userEmail]} disabled={locked} autoFocus onChange={cc => update({ cc })} />
        : <div className={styles.addCc}><button type="button" className={styles.linkButton} disabled={locked} onClick={() => setAddCc(true)}>Add CC</button></div>}
      {manySites && sites?.length === 0 && (
        <MessageBar messageBarType={MessageBarType.warning}>You can’t send requests to {team.sentenceName} for any site yet. Ask them to give you access.</MessageBar>
      )}
      {manySites && (
        <Dropdown label="Site" required placeholder={sites ? 'Choose a site' : 'Loading…'} options={(sites || []).map(s => ({ key: `site-${s.key}`, text: s.name }))}
          selectedKey={site ? `site-${site.key}` : null} disabled={locked || !sites?.length} onRenderCaretDown={renderCaret}
          errorMessage={showRequired && !site ? REQUIRED_MESSAGE : undefined}
          onChange={(_, option) => { if (option) { setSite(sites!.filter(s => `site-${s.key}` === option.key)[0]); update({ category: '', equipment: '' }); } }} />
      )}
      <TextField label="Classroom, office or location" required maxLength={100} value={answers.location} disabled={locked}
        errorMessage={missing(answers.location)} onChange={(_, value) => update({ location: value || '' })} />
      <Dropdown label="Category" required placeholder={choices ? 'Choose a category' : site || !sites ? 'Loading…' : 'Choose a site first'} options={toOptions(choices?.categories || [])}
        selectedKey={answers.category || null} disabled={locked || !choices} errorMessage={missing(answers.category)}
        onRenderCaretDown={renderCaret} onChange={(_, option) => option && chooseCategory(option.text)} />

      {needsEquipment && (
        <div>
          <div className={styles.question}>
            <span>Problem with: <strong>{answers.equipment || 'not chosen'}</strong></span>
            <button type="button" className={styles.linkButton} disabled={locked} onClick={() => setAskEquipment(true)}>
              {answers.equipment ? 'Change' : 'Choose'}
            </button>
          </div>
          {!askEquipment && missing(answers.equipment) && <p className={styles.error} role="alert">Choose the equipment you have a problem with.</p>}
        </div>
      )}

      <Dropdown label="Priority" options={toOptions(PRIORITIES)} selectedKey={answers.priority} disabled={locked}
        onRenderCaretDown={renderCaret} onChange={(_, option) => option && update({ priority: option.text })} />
      <TextField label="Subject" required maxLength={150} value={answers.subject} disabled={locked}
        errorMessage={missing(answers.subject)} onChange={(_, value) => update({ subject: value || '' })} />
      {!locked && <Suggestions service={service} team={team.key} text={answers.subject} />}
      <TextField label="What’s the problem?" required multiline rows={4} resizable={false} value={answers.description} disabled={locked}
        errorMessage={missing(answers.description)} onChange={(_, value) => update({ description: value || '' })} />

      <div>
        <div className={styles.fieldLabel}>Attachments</div>
        <input ref={fileInput} type="file" multiple hidden aria-label="Attachments" onChange={event => {
          const files: File[] = Array.from(event.target.files || []);
          event.target.value = '';
          addFiles(files).catch(() => undefined);
        }} />
        <DefaultButton text={readingFiles ? 'Adding…' : 'Add files or photos'} disabled={locked || readingFiles}
          onClick={() => fileInput.current?.click()} />
        <p className={styles.fieldHint}>Up to {formatSize(MAX_TOTAL_BYTES)} in total. Large photos are made smaller for you.</p>
        {fileError && <p className={styles.error} role="alert">{fileError}</p>}
        {attachments.length > 0 && (
          <ul className={styles.files}>
            {attachments.map((attachment, index) => (
              <li key={`${index}-${attachment.name}`}>
                <span className={styles.fileName}>{attachment.name} ({formatSize(attachment.size)})</span>
                <button type="button" className={styles.linkButton} disabled={locked || readingFiles} aria-label={`Remove ${attachment.name}`}
                  onClick={() => { setAttachments(attachments.filter(a => a !== attachment)); setFileError(''); }}>Remove</button>
              </li>
            ))}
          </ul>
        )}
      </div>

      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <PrimaryButton type="submit" className={styles.submit} disabled={sending || readingFiles || sites?.length === 0}
        text={sending ? 'Sending…' : saved ? 'Resend email' : `Send to ${team.sentenceName}`} />

      <Dialog hidden={!askEquipment} onDismiss={() => setAskEquipment(false)} minWidth={320}
        dialogContentProps={{ type: DialogType.normal, title: 'What is the problem with?' }}>
        <div className={styles.choices}>
          {choices?.equipment.map(equipment => (
            <DefaultButton key={equipment} text={equipment} onClick={() => { update({ equipment }); setAskEquipment(false); }} />
          ))}
        </div>
      </Dialog>
    </form>
  );
};
