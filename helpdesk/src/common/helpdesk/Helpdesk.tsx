import * as React from 'react';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { Checkbox } from '@fluentui/react/lib/Checkbox';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { PrimaryButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import styles from './Helpdesk.module.scss';
import { Icon } from '../components/Icons';
import { useHub } from '../components/useHub';
import { usePolling } from '../components/usePolling';
import { CHANNEL } from '../channel';
import type { IStatusService } from '../services/serviceStatus';
import { explainLoadError, RESOLVED, siteName, WAITING, type IFormChoices, type ISite, type TeamKey } from '../services/ISupportHubService';
import type { IDeskRequest, IHelpdeskService, IStaffMember } from '../services/HelpdeskService';
import { LogRequest } from './LogRequest';
import { ServiceStatus } from './ServiceStatus';
import { Reports } from './Reports';
import { RequestView } from './RequestView';
import { isAfter, readStored, requestKey, store } from '../services/unread';
import { useHoverMessage } from './useHoverMessage';
import { Avatar, renderCaret, Status, timeAgo, toOptions } from './shared';

export interface IHelpdeskProps {
  service: IHelpdeskService;
  /** For the Service status page. */
  status?: IStatusService;
  userName: string;
  userEmail: string;
  version: string;
}

export interface ITeamData {
  choices: IFormChoices;
  staff: IStaffMember[];
  statuses: string[];
}

const VIEWS = ['All open', 'Assigned to me', 'Not assigned', 'Waiting for reply', 'Resolved'] as const;
type View = typeof VIEWS[number];
const ALL_SITES: string = 'All my sites';
const ANY_CATEGORY: string = 'Any category';
const ANY_PRIORITY: string = 'Any priority';
const PRIORITY_ORDER: string[] = ['High', 'Normal', 'Low'];
const SORTS: string[] = ['Newest activity', 'Oldest first', 'Highest priority'];
const LIST_REFRESH_MS: number = 60000;
const REQUEST_REFRESH_MS: number = 30000;

export function inView(request: IDeskRequest, view: View, myId: number | undefined): boolean {
  switch (view) {
    case 'Assigned to me': return request.assignedTo !== undefined && request.assignedTo.id === myId;
    case 'Not assigned': return !request.assignedTo;
    case 'Waiting for reply': return request.status === WAITING;
    default: return true;
  }
}

export function sortRequests(requests: IDeskRequest[], sort: string): IDeskRequest[] {
  const priority = (r: IDeskRequest): number => (PRIORITY_ORDER.indexOf(r.priority) + 3) % 3;
  const recent = (a: IDeskRequest, b: IDeskRequest): number => new Date(b.modified).getTime() - new Date(a.modified).getTime();
  return requests.slice().sort((a, b) =>
    Number(b.newReply) - Number(a.newReply)
    || (sort === SORTS[1] ? new Date(a.created).getTime() - new Date(b.created).getTime() : 0)
    || (sort === SORTS[2] ? priority(a) - priority(b) : 0)
    || recent(a, b));
}

type Page = 'queue' | 'reports' | 'log' | 'status';
const DAY_MS: number = 24 * 60 * 60 * 1000;
const TIMES_KEY: string = 'support-hub-times';

/** The team and request in a link from an email. */
function readLink(): { team?: string; request?: string } {
  const query: URLSearchParams = new URLSearchParams(window.location.search);
  const team: string | undefined = query.get('team') === 'siteTeam' ? 'siteTeam' : query.get('team') === 'it' ? 'it' : undefined;
  const id: number = Number(query.get('request'));
  return { team, request: id ? requestKey({ team: (team || 'it') as TeamKey, site: query.get('site') || '', id }) : undefined };
}

export const Helpdesk: React.FC<IHelpdeskProps> = ({ service, status, userName, userEmail, version }) => {
  const hub = useHub(service, userEmail, true, false);
  const { settings, theme } = hub;
  const [link] = React.useState(readLink);
  const [teams, setTeams] = React.useState<TeamKey[]>();
  const [team, setTeam] = React.useState<TeamKey>('it');
  const [sites, setSites] = React.useState<ISite[]>([]);
  // By the key of the site, loaded as each one is needed.
  const [allData, setAllData] = React.useState<Record<string, ITeamData>>({});
  const [queue, setQueue] = React.useState<IDeskRequest[]>();
  const [resolved, setResolved] = React.useState<IDeskRequest[]>();
  /** Why something couldn't be loaded, or empty. */
  const [failed, setFailed] = React.useState('');
  const [view, setView] = React.useState<View>('All open');
  const [page, setPage] = React.useState<Page>('queue');
  const [openId, setOpenId] = React.useState<string | undefined>(link.request);
  const [site, setSite] = React.useState<string>();
  const [search, setSearch] = React.useState('');
  const [category, setCategory] = React.useState(ANY_CATEGORY);
  const [priority, setPriority] = React.useState(ANY_PRIORITY);
  const [sort, setSort] = React.useState(SORTS[0]);
  const [message, setMessage] = React.useState('');
  const hover = useHoverMessage(theme);
  // Which replies this person has already opened, on this device. Colleagues still see them as new until they look too.
  const readKey: string = `support-hub-helpdesk-read:${userEmail}`;
  const [read, setRead] = React.useState(() => readStored<Record<string, string>>(() => localStorage, readKey) || {});
  const isUnread = (request: IDeskRequest): boolean => {
    const at: string | undefined = read[requestKey(request)];
    return request.newReply && (!at || isAfter(request.modified, at));
  };
  const onRead = (request: IDeskRequest): void => {
    const all: Record<string, string> = { ...(readStored<Record<string, string>>(() => localStorage, readKey) || {}), [requestKey(request)]: request.modified };
    store(() => localStorage, readKey, all);
    setRead(all);
  };

  // The lists' addresses come from the settings, so wait for those first.
  const ready: boolean = !!settings;
  React.useEffect(() => {
    if (!ready) {
      return;
    }
    service.getMyTeams().then(mine => {
      setTeams(mine);
      setTeam(mine.filter(t => t === link.team)[0] || mine[0] || 'it');
    }, () => setTeams([]));
  }, [service, ready]);

  // Only with the intranet cards, and only for people who can change it.
  const [canSetStatus, setCanSetStatus] = React.useState(false);
  React.useEffect(() => {
    if (!ready || !status || !teams?.length) {
      return;
    }
    status.canEdit().then(setCanSetStatus, () => undefined);
    // The cards say how soon each team usually answers. Only staff can work that out, so the Helpdesk does it once a day.
    if (Date.now() - (readStored<number>(() => localStorage, TIMES_KEY) || 0) > DAY_MS) {
      store(() => localStorage, TIMES_KEY, Date.now());
      teams.forEach(t => {
        service.getTypicalTime(t).then(time => time && status.saveTypicalTime(t, time)).catch(() => undefined);
      });
    }
  }, [service, status, ready, teams]);

  const allowed: boolean = !!teams && teams.indexOf(team) !== -1;
  // Stops a slow answer for one team appearing after switching to the other.
  const current = React.useRef(team);
  current.current = team;

  const load = React.useCallback(async (): Promise<void> => {
    try {
      const { requests, failedSites, problem } = await service.getQueue(team, false);
      if (current.current === team) {
        // What was already on the screen stays for a site that couldn't be loaded this time.
        setQueue(previous => requests.concat((previous || []).filter(r => failedSites.indexOf(r.site) !== -1)));
        setFailed(problem || '');
      }
    } catch (error) {
      if (current.current === team) { setFailed(explainLoadError(error)); }
    }
  }, [service, team]);

  const loadResolved = React.useCallback(async (): Promise<void> => {
    try {
      const { requests, failedSites, problem } = await service.getQueue(team, true);
      if (current.current === team) {
        setResolved(previous => requests.concat((previous || []).filter(r => failedSites.indexOf(r.site) !== -1)));
        if (problem) { setFailed(problem); }
      }
    } catch (error) {
      if (current.current === team) { setFailed(explainLoadError(error)); }
    }
  }, [service, team]);

  React.useEffect(() => {
    if (!allowed) {
      return;
    }
    setQueue(undefined);
    setResolved(undefined);
    setAllData({});
    setSites([]);
    setSite(undefined);
    load().catch(() => undefined);
    service.getDeskSites(team).then(mine => {
      if (current.current === team) { setSites(mine); }
    }, error => setFailed(explainLoadError(error)));
  }, [service, team, allowed, load]);

  const open: IDeskRequest | undefined = openId === undefined ? undefined
    : (queue || []).concat(resolved || []).filter(r => requestKey(r) === openId)[0];
  // Until a request is opened, any one of the sites will do. It gives the user's own ID, which is the same for all of them.
  const needed: string | undefined = open ? open.site : (site === undefined ? sites[0]?.key : site);
  const data: ITeamData | undefined = needed === undefined ? undefined : allData[needed];
  React.useEffect(() => {
    if (!allowed || needed === undefined || data) {
      return;
    }
    Promise.all([service.getFormChoices(team, needed), service.getStaff(team, needed), service.getStatuses(team, needed).catch(() => [])]).then(([choices, staff, statuses]) => {
      if (current.current === team) {
        setAllData(previous => ({ ...previous, [needed]: { choices, staff, statuses: statuses.length ? statuses : ['New', 'In progress', WAITING, RESOLVED] } }));
      }
    }, error => setFailed(explainLoadError(error)));
  }, [service, team, allowed, needed, data]);

  const wantsResolved: boolean = allowed && !resolved && (view === RESOLVED
    || (openId !== undefined && !!queue && !queue.some(r => requestKey(r) === openId)));
  React.useEffect(() => { if (wantsResolved) { loadResolved().catch(() => undefined); } }, [wantsResolved, loadResolved]);

  const refresh = async (): Promise<void> => {
    await Promise.all([load(), resolved || wantsResolved ? loadResolved() : undefined]);
  };
  usePolling(refresh, openId === undefined ? LIST_REFRESH_MS : REQUEST_REFRESH_MS, allowed);
  const go = (next: Partial<{ view: View; page: Page }>): void => {
    hover.hide();
    setView(next.view || view);
    setPage(next.page || 'queue');
    setOpenId(undefined);
    setMessage('');
  };
  const switchTeam = (next: TeamKey): void => {
    if (next !== team) {
      setTeam(next);
      setCategory(ANY_CATEGORY);
      go({ view: 'All open' });
    }
  };

  const myId: number | undefined = data?.staff.filter(s => s.email.toLowerCase() === userEmail.toLowerCase())[0]?.id;
  const source: IDeskRequest[] | undefined = view === RESOLVED ? resolved : queue;
  const text: string = search.trim().toLowerCase();
  const shown: IDeskRequest[] | undefined = source && sortRequests(source.map(r => ({ ...r, newReply: isUnread(r) })).filter(r =>
    inView(r, view, myId)
    && (site === undefined || r.site === site)
    && (category === ANY_CATEGORY || r.category === category)
    && (priority === ANY_PRIORITY || r.priority === priority)
    && (!text || [`#${r.id}`, r.subject, r.description, r.location, settings ? siteName(settings, r.site) : '', r.category, r.reporter.name, r.assignedTo?.name || '']
      .some(value => value.toLowerCase().indexOf(text) !== -1))), sort);
  const manySites: boolean = sites.length > 1;
  // Sites can have their own categories, so include any that are in use.
  const categories: string[] = (data?.choices.categories || []).concat((source || []).map(r => r.category))
    .filter((name, index, all) => !!name && all.indexOf(name) === index);
  const siteOptions = [{ key: ALL_SITES, text: ALL_SITES }].concat(sites.map(x => ({ key: `site-${x.key}`, text: x.name })));
  const siteFilter: React.ReactElement | false = manySites && (
    <Dropdown ariaLabel="Site" options={siteOptions} selectedKey={site === undefined ? ALL_SITES : `site-${site}`} onRenderCaretDown={renderCaret}
      onChange={(_, option) => option && setSite(option.key === ALL_SITES ? undefined : String(option.key).substring(5))} />
  );

  const renderQueue = (): React.ReactElement => (
    <>
      <div className={styles.heading}>
        <h2>{view}</h2>
        <div className={styles.filters}>
          {siteFilter}
          <Dropdown ariaLabel="Category" options={toOptions([ANY_CATEGORY].concat(categories))} selectedKey={category}
            onRenderCaretDown={renderCaret} onChange={(_, option) => option && setCategory(option.text)} />
          <Dropdown ariaLabel="Priority" options={toOptions([ANY_PRIORITY].concat(PRIORITY_ORDER))} selectedKey={priority}
            onRenderCaretDown={renderCaret} onChange={(_, option) => option && setPriority(option.text)} />
          <Dropdown ariaLabel="Sort" options={toOptions(SORTS)} selectedKey={sort}
            onRenderCaretDown={renderCaret} onChange={(_, option) => option && setSort(option.text)} />
        </div>
      </div>
      {!shown && !failed && <Spinner label="Loading…" />}
      {shown?.length === 0 && <p className={styles.empty}>{failed ? 'Nothing to show.' : source!.length ? 'Nothing matches.' : view === RESOLVED ? 'Nothing has been resolved yet.' : 'No open requests.'}</p>}
      {!!shown?.length && (
        <table className={styles.queue}>
          <thead>
            <tr>
              <th>Request</th><th className={styles.colFrom}>From</th><th className={manySites ? styles.colSite : styles.colExtra}>{manySites ? 'Site and location' : 'Location'}</th><th className={`${styles.colExtra} ${styles.colCategory}`}>Category</th>
              <th className={styles.colPriority}>Priority</th><th className={styles.colAssigned}>Assigned to</th><th className={styles.colStatus}>Status</th><th className={styles.colUpdated}>Updated</th>
            </tr>
          </thead>
          <tbody>
            {shown.map(r => (
              <tr key={requestKey(r)} className={r.newReply ? styles.isNew : undefined} {...hover.handlers(requestKey(r), r.description)}
                onClick={() => { hover.hide(); setOpenId(requestKey(r)); setMessage(''); }}>
                <td>
                  <button type="button" className={styles.subject} data-hover-target aria-describedby={hover.describedBy(requestKey(r))}>{r.subject}</button>
                  <span className={styles.number}>#{r.id}<span className={styles.fromSmall}> from {r.reporter.name}</span>{r.newReply && <span className={styles.newLabel}>New reply</span>}</span>
                </td>
                <td className={styles.colFrom}>{r.reporter.name}</td>
                {manySites
                  ? <td className={styles.colSite}>{siteName(settings!, r.site)}<div className={styles.muted}>{r.location}</div></td>
                  : <td className={styles.colExtra}>{r.location}</td>}
                <td className={`${styles.colExtra} ${styles.colCategory}`}>{r.category}</td>
                <td className={`${styles.colPriority} ${r.priority === 'High' ? styles.high : ''}`}>{r.priority}</td>
                <td className={styles.colAssigned}>{r.assignedTo
                  ? <span className={styles.person}><Avatar name={r.assignedTo.name} small />{r.assignedTo.name}</span>
                  : <span className={styles.muted}>Unassigned</span>}</td>
                <td><Status value={r.status} /></td>
                <td className={styles.colUpdated}>{timeAgo(r.modified)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      )}
      {!!shown?.length && hover.bubble}
    </>
  );

  const renderMain = (): React.ReactElement => {
    if (page === 'status' && status) {
      return <ServiceStatus status={status} />;
    }
    if (page === 'reports') {
      return <Reports key={`${team} ${site}`} service={service} team={team} site={site} siteFilter={siteFilter} />;
    }
    if (page === 'log' && sites.length > 0 && settings) {
      return (
        <LogRequest key={team} service={service} team={settings.teams[team]} sites={sites} site={site} onCancel={() => go({})}
          onLogged={id => { refresh().catch(() => undefined); go({ view: 'All open' }); setMessage(`Request #${id} has been logged.`); }} />
      );
    }
    if (openId !== undefined) {
      if (open && data && settings) {
        return (
          <RequestView key={openId} service={service} request={open} isUnread={isUnread(open)} onRead={onRead} data={data} myId={myId} settings={settings} backLabel={view}
            onBack={() => go({})} onChanged={refresh}
            onPassedOn={text => { refresh().catch(() => undefined); go({}); setMessage(text); }} />
        );
      }
      return (queue && resolved) || failed
        ? <p className={styles.empty}>Request #{openId.split('-').pop()} wasn’t found. <button type="button" className={styles.linkButton} onClick={() => go({})}>Back to the list</button></p>
        : <Spinner label="Loading…" />;
    }
    return renderQueue();
  };

  const renderNav = (): React.ReactElement => (
    <div role="navigation" className={styles.deskMenu} aria-label="Requests">
      {teams!.length > 1
        ? <div className={styles.teamSwitch} role="group" aria-label="Team">
            {teams!.map(key => (
              <button type="button" key={key} aria-pressed={key === team} onClick={() => switchTeam(key)}>{settings!.teams[key].name}</button>
            ))}
          </div>
        : <div className={styles.teamName}>{settings!.teams[team].name}</div>}
      {VIEWS.map(name => (
        <button type="button" key={name} className={styles.navItem} aria-current={page === 'queue' && view === name ? 'page' : undefined} onClick={() => go({ view: name })}>
          {name}
          {name !== RESOLVED && queue && <span className={styles.navCount}>{queue.filter(r => inView(r, name, myId) && (site === undefined || r.site === site)).length}</span>}
        </button>
      ))}
      <hr />
      <button type="button" className={styles.navItem} aria-current={page === 'reports' ? 'page' : undefined} onClick={() => go({ page: 'reports' })}>Reports</button>
      {canSetStatus && <button type="button" className={styles.navItem} aria-current={page === 'status' ? 'page' : undefined} onClick={() => go({ page: 'status' })}>Service status</button>}
      <div className={styles.option}>
        <Checkbox label="Show messages when I hover" checked={hover.enabled} onChange={(_, checked) => hover.setEnabled(!!checked)} />
      </div>
    </div>
  );

  return (
    <ThemeProvider theme={theme.fluent} applyTo="none">
      <div className={styles.desk} style={theme.vars}>
        <header className={styles.header}>
          {settings?.logoUrl && <img className={`${styles.logo} ${theme.dark ? styles.logoOnDark : ''}`} src={settings.logoUrl} alt={settings.organisationName} />}
          <h1>Helpdesk</h1>
          {allowed && (
            <>
              <label className={styles.search}>
                <Icon name="search" size={16} />
                <input type="search" placeholder="Search requests" aria-label="Search requests" value={search}
                  onChange={event => { setSearch(event.target.value); if (page !== 'queue' || openId !== undefined) { go({}); } }} />
              </label>
              <PrimaryButton text="Log a request" disabled={!sites.length} onClick={() => go({ page: 'log' })} />
            </>
          )}
          <button type="button" className={styles.iconButton} onClick={hub.toggleDark}
            title={theme.dark ? 'Use light mode' : 'Use dark mode'} aria-label={theme.dark ? 'Use light mode' : 'Use dark mode'}>
            <Icon name={theme.dark ? 'sun' : 'moon'} />
          </button>
          <span className={styles.person}><Avatar name={userName} /><span className={styles.myName}>{userName}</span></span>
        </header>

        {!teams && <div className={styles.deskContent}><Spinner label="Loading…" /></div>}
        {teams?.length === 0 && (
          <div className={styles.deskContent}>
            <h2>You don’t have access to the Helpdesk</h2>
            <p>It’s for the teams who deal with requests. To send a request or check on one, use the {settings?.tabText} tab at the side of the page.</p>
            {hub.settingsFailed && <p>The Support Hub settings couldn’t be loaded, which may be the cause. Try refreshing the page.</p>}
          </div>
        )}
        {allowed && settings && (
          <div className={styles.deskLayout}>
            {renderNav()}
            <div className={styles.deskContent}>
              {message && <MessageBar messageBarType={MessageBarType.success} onDismiss={() => setMessage('')}>{message}</MessageBar>}
              {failed && <MessageBar messageBarType={MessageBarType.error}>Some requests couldn’t be loaded. It keeps trying by itself. {failed}</MessageBar>}
              {renderMain()}
            </div>
          </div>
        )}
        <footer className={styles.footer}>
          {CHANNEL} version {version}. Developed by <a href="https://www.farnworth.org.uk" target="_blank" rel="noopener noreferrer">Zak Farnworth</a>
        </footer>
      </div>
    </ThemeProvider>
  );
};
