import * as React from 'react';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { Checkbox } from '@fluentui/react/lib/Checkbox';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import styles from './Helpdesk.module.scss';
import { Icon } from '../components/Icons';
import { listNames, PeopleField, useNames } from '../components/PeopleField';
import { usePolling } from '../components/usePolling';
import { formatSize, MAX_TOTAL_BYTES, readAttachment, totalSize, type IAttachment } from '../services/attachments';
import { isAudioVisual, PRIORITIES, RESOLVED, siteName, type IHubSettings, type TeamKey } from '../services/ISupportHubService';
import type { IDeskChanges, IDeskRequest, IFileLink, IHelpdeskService, IThreadEntry } from '../services/HelpdeskService';
import type { ITeamData } from './Helpdesk';
import { articleText, type IArticle } from '../services/IKnowledgeService';
import { InsertArticle } from './InsertArticle';
import { findMentions, MentionField, MentionText } from './MentionField';
import { Avatar, formatDate, renderCaret, toOptions } from './shared';

export interface IRequestViewProps {
  service: IHelpdeskService;
  request: IDeskRequest;
  data: ITeamData;
  /** The signed-in user's ID, if they are one of the staff. */
  myId: number | undefined;
  settings: IHubSettings;
  backLabel: string;
  /** Whether this person has yet to see the latest reply. */
  isUnread: boolean;
  onRead: (request: IDeskRequest) => void;
  onBack: () => void;
  onChanged: () => Promise<void>;
  onPassedOn: (message: string) => void;
}

const NOTES_REFRESH_MS: number = 30000;
const NOBODY: string = 'nobody';
const withCurrent = (values: string[], current: string): string[] => !current || values.indexOf(current) !== -1 ? values : values.concat(current);

export const RequestView: React.FC<IRequestViewProps> = ({ service, request, isUnread, onRead, data, myId, settings, backLabel, onBack, onChanged, onPassedOn }) => {
  const [entries, setEntries] = React.useState<IThreadEntry[]>();
  const [files, setFiles] = React.useState<IFileLink[]>([]);
  const [tab, setTab] = React.useState<'reply' | 'note'>('reply');
  const [reply, setReply] = React.useState('');
  const [note, setNote] = React.useState('');
  const knowledge = service.getKnowledge();
  const [articles, setArticles] = React.useState<IArticle[]>([]);
  const [attachments, setAttachments] = React.useState<IAttachment[]>([]);
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const [warning, setWarning] = React.useState('');
  const [replyToAll, setReplyToAll] = React.useState(true);
  const [editCc, setEditCc] = React.useState(false);
  const nameOf = useNames(service, request.cc);
  const [confirmPass, setConfirmPass] = React.useState(false);
  // Kept from when the request was opened, so the New label stays while it is being read.
  const [hadReply, setHadReply] = React.useState(isUnread);
  React.useEffect(() => {
    // Not until the conversation is on the screen.
    if (isUnread && entries) {
      setHadReply(true);
      onRead(request);
    }
  }, [isUnread, entries, request, onRead]);
  const fileInput = React.useRef<HTMLInputElement>(null);

  const team = settings.teams[request.team];
  const otherKey: TeamKey = request.team === 'it' ? 'siteTeam' : 'it';
  const other = settings.teams[otherKey];
  const otherEmail: string | undefined = settings.sites.filter(site => site.key === request.site)[0]?.teamEmails[otherKey];
  const place: string = siteName(settings, request.site);
  const firstName: string = request.reporter.name.split(' ')[0];

  const load = React.useCallback(async (): Promise<void> => {
    try {
      const thread = await service.getThread(request);
      setEntries(thread.entries);
      setFiles(thread.files);
    } catch {
      setError('The conversation couldn’t be loaded.');
    }
  }, [service, request.id, request.modified]);
  React.useEffect(() => { load().catch(() => undefined); }, [load]);

  // The list refresh brings in replies. This is for internal notes, which don't change the request itself.
  usePolling(async () => {
    if (!busy) {
      const thread = await service.getThread(request);
      setEntries(thread.entries);
      setFiles(thread.files);
    }
  }, NOTES_REFRESH_MS);

  /** Runs an action, then shows the result. Returns false if it failed. */
  const run = async (action: () => Promise<void>, failure: string): Promise<boolean> => {
    setBusy(true);
    setError('');
    setWarning('');
    try {
      await action();
      await onChanged();
      await load();
      return true;
    } catch {
      setError(failure);
      return false;
    } finally {
      setBusy(false);
    }
  };

  const change = async (changes: IDeskChanges, files: IAttachment[] = [], sent: IArticle[] = []): Promise<boolean> => run(async () => {
    setWarning(await service.applyChanges(request, changes, files) || '');
    if (sent.length) {
      // The reply has gone by now, so this mustn't make it look as if it hasn't.
      await service.linkArticles(request, sent).catch(() => undefined);
    }
  }, 'That couldn’t be saved. Try again.');

  /** Emails anyone named with @, after the reply or note itself has been saved. */
  const tellMentioned = async (text: string, isNote: boolean): Promise<void> => {
    const people = findMentions(text, data.staff);
    const message: string | undefined = people.length ? await service.emailMentions(request, text, people, isNote) : undefined;
    if (message) {
      setWarning(message);
    }
  };

  const sendReply = async (resolve: boolean): Promise<void> => {
    // Replying takes the request, if nobody has it yet, and starts it if it was new.
    const me = data.staff.filter(s => s.id === myId)[0];
    const changes: IDeskChanges = { reply: reply.trim(), onlyReporter: !replyToAll };
    if (resolve) {
      changes.status = RESOLVED;
    } else if (request.status === 'New') {
      changes.status = 'In progress';
    }
    if (me && !request.assignedTo) {
      changes.assignedTo = me;
    }
    const text: string = reply.trim();
    if (await change(changes, attachments, articles.filter(article => text.indexOf(article.url) !== -1))) {
      await tellMentioned(text, false);
      setReply('');
      setArticles([]);
      setAttachments([]);
      setHadReply(false);
      setReplyToAll(true);
    }
  };

  const sendNote = async (): Promise<void> => {
    const text: string = note.trim();
    if (await run(() => service.addNote(request, text), 'The note couldn’t be added. Try again.')) {
      setNote('');
      await tellMentioned(text, true);
    }
  };

  const addFiles = async (chosen: File[]): Promise<void> => {
    const next: IAttachment[] = [...attachments];
    for (const file of chosen) {
      try {
        const attachment: IAttachment = await readAttachment(file);
        if (totalSize(next) + attachment.size > MAX_TOTAL_BYTES) {
          throw new Error('Too large');
        }
        next.push(attachment);
      } catch {
        setError(`Couldn’t add ${file.name}. Files can total up to ${formatSize(MAX_TOTAL_BYTES)}.`);
      }
    }
    setAttachments(next);
  };

  const insertArticle = (article: IArticle): void => {
    const [text, setText] = tab === 'reply' ? [reply, setReply] : [note, setNote];
    // On a line of its own, which is what turns it into a link.
    setText(`${text.replace(/\s+$/, '')}${text.trim() ? '\n\n' : ''}${articleText(article)}\n`);
    if (tab === 'reply') { setArticles(articles.concat(article)); }
  };

  const passOn = async (): Promise<void> => {
    setConfirmPass(false);
    setBusy(true);
    setError('');
    try {
      const id: number = await service.passOn(request, otherKey);
      onPassedOn(`Request #${request.id} is now ${other.name} #${id}. ${request.reporter.name} has been told.`);
    } catch {
      setError(`The request couldn’t be passed to ${other.sentenceName}. Try again.`);
      setBusy(false);
    }
  };

  const picker: React.ReactElement | undefined = knowledge && (
    <InsertArticle key={tab} service={service} knowledge={knowledge} team={request.team} subject={request.subject} includeInternal={tab === 'note'} disabled={busy} onChoose={insertArticle} />
  );
  const messages: IThreadEntry[] = (entries || []).filter(e => e.kind !== 'change');
  const history: IThreadEntry[] = (entries || []).filter(e => e.kind === 'change');
  const lastReply: IThreadEntry | undefined = messages.filter(e => e.kind === 'reply').slice(-1)[0];

  return (
    <div className={styles.requestLayout}>
      <div className={styles.conversation}>
        <button type="button" className={styles.back} onClick={onBack}><Icon name="back" size={16} /> {backLabel}</button>
        <h2>{request.subject}</h2>
        <p className={styles.muted}>#{request.id} from {request.reporter.name}, {place && `${place}, `}{request.location}</p>

        <ol className={styles.messages} aria-live="polite">
          <li>
            <Avatar name={request.reporter.name} />
            <div className={styles.messageBody}>
              <strong>{request.reporter.name}</strong> <span className={styles.when}>{formatDate(request.created)}</span>
              <p>{request.description}</p>
              {files.length > 0 && (
                <ul className={styles.attachments}>
                  {files.map(file => (
                    <li key={file.url}>
                      <a href={file.url} target="_blank" rel="noopener noreferrer">
                        {/\.(jpe?g|png|gif|webp)$/i.test(file.name) && <img src={file.url} alt="" />}{file.name}
                      </a>
                    </li>
                  ))}
                </ul>
              )}
            </div>
          </li>
          {!entries && !error && <Spinner label="Loading…" />}
          {messages.map(entry => {
            const isNew: boolean = hadReply && entry === lastReply && (entry.fromReporter || !!entry.byEmail);
            return (
              <li key={entry.id} className={entry.kind === 'note' ? styles.note : isNew ? styles.isNew : undefined}>
                <Avatar name={entry.author} />
                <div className={styles.messageBody}>
                  <strong>{entry.author}</strong> <span className={styles.when}>{formatDate(entry.created)}{entry.byEmail && ', by email'}</span>
                  {isNew && <span className={styles.newLabel}>New</span>}
                  {entry.kind === 'note' && <span className={styles.when}>Internal note, only {team.name} can see this</span>}
                  <p><MentionText text={entry.text} people={data.staff} /></p>
                </div>
              </li>
            );
          })}
        </ol>

        {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
        {warning && <MessageBar messageBarType={MessageBarType.warning}>{warning}</MessageBar>}

        <div className={styles.composer}>
          <div className={styles.tabs} role="tablist">
            <button type="button" role="tab" aria-selected={tab === 'reply'} onClick={() => setTab('reply')}>Reply to {firstName}</button>
            <button type="button" role="tab" aria-selected={tab === 'note'} onClick={() => setTab('note')}>Internal note</button>
          </div>
          {tab === 'reply'
            ? <MentionField key="reply" label={`Reply to ${firstName}`} value={reply} disabled={busy} people={data.staff} onChange={setReply}
                placeholder={`Type your reply. ${firstName} will get it by email and in the ${settings.tabText} panel. Type @ to mention someone in your team.`} />
            : <MentionField key="note" label="Internal note" value={note} disabled={busy} people={data.staff} onChange={setNote}
                placeholder={`Type a note. Only ${team.name} can see it. Type @ to email someone in your team about it.`} />}
          {tab === 'reply' && request.cc.length > 0 && (
            <div className={styles.recipients}>
              <Checkbox label={`Also send to ${listNames(request.cc.map(nameOf))}`} checked={replyToAll} disabled={busy} onChange={(_, checked) => setReplyToAll(!!checked)} />
            </div>
          )}
          {tab === 'reply' && attachments.length > 0 && (
            <ul className={styles.chosenFiles}>
              {attachments.map((file, index) => (
                <li key={`${index}-${file.name}`}>{file.name} ({formatSize(file.size)})
                  <button type="button" className={styles.linkButton} disabled={busy} aria-label={`Remove ${file.name}`}
                    onClick={() => setAttachments(attachments.filter(a => a !== file))}>Remove</button>
                </li>
              ))}
            </ul>
          )}
          <div className={styles.composerButtons}>
            {tab === 'reply'
              ? <>
                  <PrimaryButton text={busy ? 'Saving…' : 'Send'} disabled={busy || !reply.trim()} onClick={() => { sendReply(false).catch(() => undefined); }} />
                  {request.status !== RESOLVED && (
                    <DefaultButton text="Send and resolve" disabled={busy || !reply.trim()} onClick={() => { sendReply(true).catch(() => undefined); }} />
                  )}
                  <input ref={fileInput} type="file" multiple hidden aria-label="Attach a file" onChange={event => {
                    const chosen: File[] = Array.from(event.target.files || []);
                    event.target.value = '';
                    addFiles(chosen).catch(() => undefined);
                  }} />
                  <span className={styles.composerLinks}>
                    {picker}
                    <button type="button" className={styles.linkButton} disabled={busy} onClick={() => fileInput.current?.click()}>Attach a file</button>
                  </span>
                </>
              : <>
                  <PrimaryButton text={busy ? 'Saving…' : 'Add note'} disabled={busy || !note.trim()} onClick={() => { sendNote().catch(() => undefined); }} />
                  <span className={styles.composerLinks}>{picker}</span>
                </>}
          </div>
        </div>
      </div>

      <aside className={styles.details}>
        {request.newReply && (
          <button type="button" className={styles.linkButton} disabled={busy}
            onClick={() => { run(() => service.markRead(request), 'That couldn’t be saved. Try again.').catch(() => undefined); }}>Mark the reply as dealt with</button>
        )}
        <Dropdown label="Status" options={toOptions(withCurrent(data.statuses, request.status))} selectedKey={request.status} disabled={busy}
          onRenderCaretDown={renderCaret} onChange={(_, option) => { if (option && option.text !== request.status) { change({ status: option.text }).catch(() => undefined); } }} />
        <Dropdown label="Assigned to" disabled={busy} selectedKey={request.assignedTo ? request.assignedTo.id : NOBODY} onRenderCaretDown={renderCaret}
          options={[{ key: NOBODY as string | number, text: 'Unassigned' }]
            .concat(data.staff.map(s => ({ key: s.id, text: s.name })))
            .concat(request.assignedTo && !data.staff.some(s => s.id === request.assignedTo!.id) ? [{ key: request.assignedTo.id, text: request.assignedTo.name }] : [])}
          onChange={(_, option) => { if (option) { change({ assignedTo: data.staff.filter(s => s.id === option.key)[0] || null }).catch(() => undefined); } }} />
        <Dropdown label="Priority" options={toOptions(withCurrent(PRIORITIES, request.priority))} selectedKey={request.priority} disabled={busy}
          onRenderCaretDown={renderCaret} onChange={(_, option) => { if (option) { change({ priority: option.text }).catch(() => undefined); } }} />
        <Dropdown label="Category" options={toOptions(withCurrent(data.choices.categories, request.category))} selectedKey={request.category} disabled={busy}
          onRenderCaretDown={renderCaret} onChange={(_, option) => { if (option) { change({ category: option.text }).catch(() => undefined); } }} />
        {request.team === 'it' && isAudioVisual(request.category) && (
          <Dropdown label="Equipment" options={toOptions(withCurrent(data.choices.equipment, request.equipment))} selectedKey={request.equipment} disabled={busy}
            onRenderCaretDown={renderCaret} onChange={(_, option) => { if (option) { change({ equipment: option.text }).catch(() => undefined); } }} />
        )}
        <hr />
        <dl>
          <dt>From</dt><dd>{request.reporter.name}<br /><a href={`mailto:${request.reporter.email}`}>{request.reporter.email}</a></dd>
          {place && <><dt>Site</dt><dd>{place}</dd></>}
          <dt>Location</dt><dd>{request.location}</dd>
          {request.raisedBy && <><dt>Raised by</dt><dd>{request.raisedBy}</dd></>}
          <dt>CC</dt>
          <dd>
            {request.cc.map(address => <div key={address} title={address}>{nameOf(address)}</div>)}
            <button type="button" className={styles.linkButton} aria-expanded={editCc} onClick={() => setEditCc(!editCc)}>{editCc ? 'Done' : request.cc.length ? 'Change' : 'Add'}</button>
          </dd>
          {editCc && (
            <dd className={styles.editCc}>
              <PeopleField service={service} value={request.cc} exclude={[request.reporter.email]} disabled={busy} hideLabel autoFocus
                onChange={cc => { run(() => service.setCc(request, cc), 'The people copied in couldn’t be changed. Try again.').catch(() => undefined); }} />
            </dd>
          )}
          <dt>Sent</dt><dd>{formatDate(request.created)}</dd>
          {request.articles.length > 0 && (
            <><dt>Articles</dt><dd>{request.articles.map(link => <div key={link.url}><a href={link.url} target="_blank" rel="noopener noreferrer">{link.title}</a></div>)}</dd></>
          )}
        </dl>
        {history.length > 0 && (
          <>
            <h3>History</h3>
            <ul className={styles.history}>
              {history.map(entry => <li key={entry.id}>{entry.text}<span>{entry.author}, {formatDate(entry.created)}</span></li>)}
            </ul>
          </>
        )}
        {request.status !== RESOLVED && otherEmail && (
          <DefaultButton text={`Pass to ${other.name}`} disabled={busy} onClick={() => setConfirmPass(true)} />
        )}
      </aside>

      <Dialog hidden={!confirmPass} onDismiss={() => setConfirmPass(false)} minWidth={360} dialogContentProps={{
        type: DialogType.normal, title: `Pass to ${other.name}?`,
        subText: `${other.name} gets the request, the replies and any files. Your internal notes stay here. It closes in your list, and ${request.reporter.name} is told.`
      }}>
        <DialogFooter>
          <PrimaryButton text="Pass it on" onClick={() => { passOn().catch(() => undefined); }} />
          <DefaultButton text="Cancel" onClick={() => setConfirmPass(false)} />
        </DialogFooter>
      </Dialog>
    </div>
  );
};
