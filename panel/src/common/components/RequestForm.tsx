import * as React from 'react';
import { TextField } from '@fluentui/react/lib/TextField';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogType } from '@fluentui/react/lib/Dialog';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import styles from './SupportHub.module.scss';
import { Icon } from './Icons';
import {
  isAudioVisual, PRIORITIES, type IFormChoices, type ISavedRequest, type ISupportHubService, type ISupportRequest, type ITeam
} from '../services/ISupportHubService';
import { formatSize, MAX_TOTAL_BYTES, readAttachment, totalSize, type IAttachment } from '../services/attachments';

export interface IRequestFormProps {
  service: ISupportHubService;
  userName: string;
  userEmail: string;
  team: ITeam;
  teamEmail: string;
  /** Optional link to the team's website. */
  websiteUrl?: string;
  requestsLabel: string;
  trackRequests: boolean;
  onBack: () => void;
}

type Answers = Omit<ISupportRequest, 'name' | 'email' | 'attachments'>;

const EMPTY: Answers = { location: '', category: '', equipment: '', priority: 'Normal', subject: '', description: '' };
const REQUIRED_MESSAGE: string = 'This field is required.';
const toOptions = (values: string[]): { key: string; text: string }[] => values.map(v => ({ key: v, text: v }));
const renderCaret = (): React.ReactElement => <Icon name="down" size={16} />;

export const RequestForm: React.FC<IRequestFormProps> = ({ service, userName, userEmail, team, teamEmail, websiteUrl, requestsLabel, trackRequests, onBack }) => {
  const [answers, setAnswers] = React.useState<Answers>(EMPTY);
  const [attachments, setAttachments] = React.useState<IAttachment[]>([]);
  const [fileError, setFileError] = React.useState('');
  const [readingFiles, setReadingFiles] = React.useState(false);
  const [askEquipment, setAskEquipment] = React.useState(false);
  const [status, setStatus] = React.useState<'editing' | 'sending' | 'sent'>('editing');
  const [error, setError] = React.useState('');
  // Set once the request is in the list, so a retry only resends the email.
  const [saved, setSaved] = React.useState<ISavedRequest>();
  const [showRequired, setShowRequired] = React.useState(false);
  const [choices, setChoices] = React.useState<IFormChoices>();
  React.useEffect(() => {
    let current: boolean = true;
    service.getFormChoices(team.key).then(loaded => { if (current) { setChoices(loaded); } }, () => undefined);
    return () => { current = false; };
  }, [service, team.key]);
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
    if (![location, category, subject, description].every(a => a.trim()) || (needsEquipment && !equipment)) {
      setShowRequired(true);
      return;
    }
    setStatus('sending');
    setError('');
    let stored: ISavedRequest | undefined = saved;
    const request: ISupportRequest = { ...answers, name: userName, email: userEmail, attachments };
    try {
      if (trackRequests && !stored) {
        stored = await service.saveRequest(team.key, request);
        setSaved(stored);
      }
      await service.sendSupportRequest(team.key, request, teamEmail, stored?.id);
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
        <p className={styles.intro}>{team.name} has been emailed. A copy is in your Sent Items.
          {saved && ` Your reference is ${team.name} #${saved.id}. Follow it in ${requestsLabel}.`}</p>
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

      <TextField label="Your name" value={userName} readOnly />
      <TextField label="Classroom, office or location" required maxLength={100} value={answers.location} disabled={locked}
        errorMessage={missing(answers.location)} onChange={(_, value) => update({ location: value || '' })} />
      <Dropdown label="Category" required placeholder={choices ? 'Choose a category' : 'Loading…'} options={toOptions(choices?.categories || [])}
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
      <PrimaryButton type="submit" className={styles.submit} disabled={sending || readingFiles}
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
