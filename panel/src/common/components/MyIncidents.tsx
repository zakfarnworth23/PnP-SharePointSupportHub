import * as React from 'react';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { TextField } from '@fluentui/react/lib/TextField';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import styles from './SupportHub.module.scss';
import { Icon } from './Icons';
import { LinkText } from './LinkText';
import { PeopleField, useNames } from './PeopleField';
import { FILTERS, matchesFilter, RESOLVED, siteName } from '../services/ISupportHubService';
import type { IHubSettings, ISupportHubService, ITeam, ITrackedRequest, IUpdate, RequestFilter, TeamKey } from '../services/ISupportHubService';
import { isAfter, lastSeen, requestKey } from '../services/unread';
import { usePolling } from './usePolling';

const LIST_REFRESH_MS: number = 60000;
const DETAIL_REFRESH_MS: number = 30000;

const formatDate = (value: string): string =>
  new Date(value).toLocaleString(undefined, { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' });

const TeamBadge: React.FC<{ team: ITeam }> = ({ team }) => (
  <span className={team.key === 'it' ? styles.badgeIT : styles.badgeSiteTeam}>{team.name}</span>
);

const Status: React.FC<{ value: string }> = ({ value }) => (
  <span className={styles.status}>{value}</span>
);

interface IRequestDetailProps {
  service: ISupportHubService;
  request: ITrackedRequest;
  team: ITeam;
  /** Empty if there is only one site. */
  place: string;
  userEmail: string;
  onSeen: (request: ITrackedRequest, at: string) => void;
  onClosed: () => void;
  onCc: (cc: string[]) => void;
}

const RequestDetail: React.FC<IRequestDetailProps> = ({ service, request, team, place, userEmail, onSeen, onClosed, onCc }) => {
  const [updates, setUpdates] = React.useState<IUpdate[]>();
  const [text, setText] = React.useState('');
  const [posting, setPosting] = React.useState(false);
  const [error, setError] = React.useState('');
  // Kept from when the request was opened, so the New labels stay while it is being read.
  // Entries the Helpdesk flagged as new, which stay marked while the request is open.
  const [flagged, setFlagged] = React.useState<string[]>([]);
  const current = React.useRef(request);
  current.current = request;
  const [editCc, setEditCc] = React.useState(false);
  const nameOf = useNames(service, request.cc);
  const [confirmClose, setConfirmClose] = React.useState(false);
  const [reason, setReason] = React.useState('');
  const [seenBefore] = React.useState(() => lastSeen(userEmail, request));

  const load = React.useCallback(async (): Promise<void> => {
    try {
      const loaded: IUpdate[] = await service.getUpdates(current.current);
      // The request may have been refreshed while that was loading.
      const latest: ITrackedRequest = current.current;
      setUpdates(loaded);
      if (latest.newForUser && loaded.length) {
        setFlagged(previous => previous.concat(loaded[0].id));
      }
      onSeen(latest, loaded.length && isAfter(loaded[0].created, latest.modified) ? loaded[0].created : latest.modified);
    } catch {
      setError('Updates couldn’t be loaded.');
    }
  }, [service, request.team, request.id, request.modified, onSeen]);
  React.useEffect(() => { load().catch(() => undefined); }, [load]);

  const post = async (): Promise<void> => {
    setPosting(true);
    setError('');
    const update: string = text.trim();
    try {
      await service.addUpdate(request, update);
      setText('');
    } catch {
      setError('Your update couldn’t be added. Try again.');
      setPosting(false);
      return;
    }
    await load();
    try {
      await service.emailUpdate(request, update);
    } catch {
      setError(`Your update was added, but ${team.sentenceName} couldn’t be emailed about it.`);
    }
    setPosting(false);
  };

  const close = async (): Promise<void> => {
    setConfirmClose(false);
    setPosting(true);
    setError('');
    try {
      await service.closeRequest(request, reason.trim());
    } catch {
      setError('Your request couldn’t be closed. Try again.');
      setPosting(false);
      return;
    }
    onClosed();
    await load();
    try {
      await service.emailUpdate(request, reason.trim() || 'I’ve closed this request.', true);
    } catch {
      setError(`Your request was closed, but ${team.sentenceName} couldn’t be emailed about it.`);
    }
    setReason('');
    setPosting(false);
  };

  const changeCc = async (cc: string[]): Promise<void> => {
    setPosting(true);
    setError('');
    try {
      await service.setCc(request, cc);
      onCc(cc);
    } catch {
      setError('The people copied in couldn’t be changed. Try again.');
    }
    setPosting(false);
  };

  return (
    <>
      <TeamBadge team={team} />
      <h2 className={styles.title}>{request.subject}</h2>
      <p className={styles.intro}>#{request.id}, sent {formatDate(request.created)}</p>
      <dl className={styles.details}>
        <dt>Status</dt><dd><Status value={request.status} /></dd>
        {place && <><dt>Site</dt><dd>{place}</dd></>}
        <dt>Location</dt><dd>{request.location}</dd>
        <dt>Category</dt><dd>{request.category}{request.equipment && ` (${request.equipment})`}</dd>
        <dt>Problem</dt><dd>{request.description}</dd>
        {request.raisedBy && <><dt>Raised by</dt><dd>{request.raisedBy}</dd></>}
        <dt>CC</dt>
        <dd title={request.cc.join(', ')}>{request.cc.map(nameOf).join(', ')}{request.cc.length > 0 && ' '}
          <button type="button" className={styles.linkButton} aria-expanded={editCc} onClick={() => setEditCc(!editCc)}>{editCc ? 'Done' : request.cc.length ? 'Change' : 'Add'}</button>
        </dd>
      </dl>

      {editCc && (
        <PeopleField service={service} value={request.cc} exclude={[userEmail]} disabled={posting} hideLabel autoFocus
          onChange={cc => { changeCc(cc).catch(() => undefined); }} />
      )}

      {request.status !== RESOLVED && (
        <DefaultButton className={styles.submit} text="Close this request" disabled={posting} onClick={() => setConfirmClose(true)} />
      )}
      <Dialog hidden={!confirmClose} onDismiss={() => setConfirmClose(false)} minWidth={320} dialogContentProps={{
        type: DialogType.normal, title: 'Close this request?', subText: `Use this if it’s fixed or you don’t need it any more. ${team.name} will be told.`
      }}>
        <TextField label="Reason (optional)" multiline rows={2} resizable={false} maxLength={1000} value={reason} onChange={(_, value) => setReason(value || '')} />
        <DialogFooter>
          <PrimaryButton text="Close request" onClick={() => { close().catch(() => undefined); }} />
          <DefaultButton text="Keep it open" onClick={() => setConfirmClose(false)} />
        </DialogFooter>
      </Dialog>

      <TextField label="Add an update" multiline rows={3} resizable={false} maxLength={4000} value={text} disabled={posting}
        onChange={(_, value) => setText(value || '')} />
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <PrimaryButton className={styles.submit} text={posting ? 'Sending…' : 'Send update'} disabled={posting || !text.trim()}
        onClick={() => { post().catch(() => undefined); }} />

      <h3 className={styles.subtitle}>Updates</h3>
      {!updates && !error && <Spinner label="Loading…" />}
      {updates?.length === 0 && <p className={styles.fieldHint}>No updates yet.</p>}
      {!!updates?.length && (
        <ul className={styles.updates} aria-live="polite">
          {updates.map(update => {
            const isNew: boolean = flagged.indexOf(update.id) !== -1 || (!update.mine && isAfter(update.created, seenBefore));
            return (
              <li key={update.id} className={isNew ? styles.isNew : undefined}>
                <div className={styles.updateHeader}>
                  <strong>{update.author}</strong>
                  <span className={styles.buttonHint}>{formatDate(update.created)}{update.byEmail && ', by email'}</span>
                  {isNew && <span className={styles.newLabel}>New</span>}
                </div>
                <div><LinkText text={update.text} /></div>
              </li>
            );
          })}
        </ul>
      )}
    </>
  );
};

export interface IMyIncidentsProps {
  service: ISupportHubService;
  settings: IHubSettings;
  userEmail: string;
  /** Keys of requests with something new from a team. */
  unread: string[];
  onSeen: (request: ITrackedRequest, at: string) => void;
  /** The key of a request to start at. */
  openRequest?: string;
  onBack: () => void;
}

/** The signed-in user's own requests, with the status the team has set and the entries in the Updates column. */
export const MyIncidents: React.FC<IMyIncidentsProps> = ({ service, settings, userEmail, unread, onSeen, openRequest, onBack }) => {
  const [requests, setRequests] = React.useState<ITrackedRequest[]>();
  const [failed, setFailed] = React.useState<TeamKey[]>([]);
  const [filter, setFilter] = React.useState<RequestFilter>('Open');
  const [selected, setSelected] = React.useState<ITrackedRequest>();
  const { teams, requestsLabel } = settings;

  React.useEffect(() => {
    let current: boolean = true;
    const keys: TeamKey[] = ['it', 'siteTeam'];
    // Loaded separately, so a problem with one list doesn't hide the other.
    Promise.all(keys.map(team => service.getMyRequests(team).catch(() => undefined))).then(results => {
      if (current) {
        setFailed(keys.filter((_, index) => !results[index]));
        const all: ITrackedRequest[] = results.reduce<ITrackedRequest[]>((list, result) => list.concat(result || []), []);
        setRequests(all);
        setSelected(all.filter(r => requestKey(r) === openRequest)[0]);
      }
    }, () => undefined);
    return () => { current = false; };
  }, [service, openRequest]);

  const update = (request: ITrackedRequest, changes: Partial<ITrackedRequest>): void => {
    const apply = (r: ITrackedRequest): ITrackedRequest => requestKey(r) === requestKey(request) ? { ...r, ...changes } : r;
    setRequests(previous => previous?.map(apply));
    setSelected(previous => previous && apply(previous));
  };
  const cleared = React.useRef<string[]>([]);
  const seen = React.useCallback((request: ITrackedRequest, at: string): void => {
    onSeen(request, at);
    // Once for each change, because another reply can arrive while the request is open.
    const change: string = `${requestKey(request)} ${request.modified}`;
    if (request.newForUser && cleared.current.indexOf(change) === -1) {
      cleared.current.push(change);
      service.clearNew(request).catch(() => undefined);
      update(request, { newForUser: false });
    }
  }, [service, onSeen]);

  // Refreshes quietly: if it fails, what is already on the screen stays.
  const refresh = async (): Promise<void> => {
    const keys: TeamKey[] = selected ? [selected.team] : ['it', 'siteTeam'];
    const results = await Promise.all(keys.map(team => service.getMyRequests(team).catch(() => undefined)));
    keys.forEach((team, index) => {
      const loaded: ITrackedRequest[] | undefined = results[index];
      if (loaded) {
        setRequests(previous => (previous || []).filter(r => r.team !== team).concat(loaded));
        setFailed(previous => previous.filter(t => t !== team));
        setSelected(previous => previous && (loaded.filter(r => requestKey(r) === requestKey(previous))[0] || previous));
      }
    });
  };
  usePolling(refresh, selected ? DETAIL_REFRESH_MS : LIST_REFRESH_MS, !!requests);

  const isUnread = (request: ITrackedRequest): boolean => unread.indexOf(requestKey(request)) !== -1;
  // Anything new comes first, then the most recently sent.
  const shown: ITrackedRequest[] | undefined = requests
    ?.filter(r => matchesFilter(r, filter))
    .sort((a, b) => Number(isUnread(b)) - Number(isUnread(a)) || b.created.localeCompare(a.created));

  return (
    <div className={styles.form}>
      <button type="button" className={styles.back} onClick={() => selected ? setSelected(undefined) : onBack()}>
        <Icon name="back" size={16} /> {selected ? requestsLabel : 'Back'}
      </button>
      {selected && (
        <RequestDetail key={requestKey(selected)} service={service} request={selected} team={teams[selected.team]} place={siteName(settings, selected.site)}
          userEmail={userEmail} onSeen={seen} onClosed={() => update(selected, { status: RESOLVED, modified: new Date().toISOString() })}
          onCc={cc => update(selected, { cc })} />
      )}
      {!selected && (
        <>
          <h2 className={styles.title}>{requestsLabel}</h2>
          <div className={styles.filters} role="group" aria-label="Filter">
            {FILTERS.map(option => {
              // Points to a reply on a request that has been resolved, which the Open filter doesn't show.
              const count: number = option === 'Resolved' ? (requests || []).filter(r => isUnread(r) && matchesFilter(r, option)).length : 0;
              return (
                <button type="button" key={option} className={styles.filter} aria-pressed={option === filter} onClick={() => setFilter(option)}>
                  {option}
                  {count > 0 && <span className={styles.filterCount} aria-label={`${count} new`}>{count}</span>}
                </button>
              );
            })}
          </div>
          {failed.map(team => (
            <MessageBar key={team} messageBarType={MessageBarType.error}>Your {teams[team].name} requests couldn’t be loaded.</MessageBar>
          ))}
          {!shown && <Spinner label="Loading…" />}
          {shown?.length === 0 && failed.length === 0 && <p>{requests!.length ? (filter === 'Open' ? 'You have no open requests.' : 'Nothing to show for this filter.') : 'You haven’t sent any requests yet.'}</p>}
          {shown?.map(request => (
            <button type="button" key={requestKey(request)} onClick={() => setSelected(request)}
              className={isUnread(request) ? `${styles.requestRow} ${styles.isNew}` : styles.requestRow}>
              <span className={styles.buttonText}>
                <span className={styles.badgeRow}>
                  <TeamBadge team={teams[request.team]} />
                  {isUnread(request) && <span className={styles.newLabel}>New update</span>}
                </span>
                <span className={styles.requestSubject}>{request.subject}</span>
                <span className={styles.buttonHint}>#{request.id}, {siteName(settings, request.site) && `${siteName(settings, request.site)}, `}sent {formatDate(request.created)}</span>
              </span>
              <Status value={request.status} />
            </button>
          ))}
        </>
      )}
    </div>
  );
};
