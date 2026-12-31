import * as React from 'react';
import { Panel } from '@fluentui/react/lib/Panel';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import styles from './Cards.module.scss';
import { Card, type ICardProps, type Tone } from './Card';
import { useHub } from '../components/useHub';
import { usePolling } from '../components/usePolling';
import { ago, describeHelped, firstPicture, pickRequest, shortText, teamAtStart, type CardKind, type CardSize, type RequestMoment } from '../services/cards';
import type { ICardServices } from '../services/cardServices';
import type { IDeskRequest } from '../services/HelpdeskService';
import { openPanel, samePage, type IArea, type IArticle, type IKnowledgeService } from '../services/IKnowledgeService';
import { RESOLVED, type IHubSettings, type ITrackedRequest, type IUpdate, type TeamKey } from '../services/ISupportHubService';
import { describeTime, type IService, type ITypicalTime, type ServiceState } from '../services/serviceStatus';
import { cacheUnread, findUnread, getCachedUnread, requestKey } from '../services/unread';

export interface ISupportCardProps {
  services: ICardServices;
  userEmail: string;
  card: CardKind;
  size: CardSize;
  /** Instead of the usual one, for cards whose heading doesn't come from live information. */
  heading: string;
  /** popular, newest, or an area's key, a bar and an article's number. */
  article: string;
  showTimes: boolean;
  /** Whether the page is being edited, when a card with nothing to show says why. */
  editing: boolean;
}

const REFRESH_MS: number = 2 * 60 * 1000;
const TEAMS: TeamKey[] = ['it', 'siteTeam'];

interface IInner extends ISupportCardProps {
  settings: IHubSettings;
  /** Shows this only while the page is being edited. */
  hint: (text: string) => React.ReactElement | null; // eslint-disable-line @rushstack/no-new-null
  dark: React.CSSProperties;
}

/** Loads something now and then every two minutes, or when someone comes back to the page. Undefined until it has loaded, and null if it can't be. */
function useLive<T>(load: () => Promise<T>, deps: React.DependencyList): T | null | undefined { // eslint-disable-line @rushstack/no-new-null
  const [value, setValue] = React.useState<T | null>();
  const latest = React.useRef(0);
  const run = async (): Promise<void> => {
    const turn: number = ++latest.current;
    try {
      const loaded: T = await load();
      if (turn === latest.current) { setValue(() => loaded); }
    } catch {
      // Keeps what's there already if the connection drops.
      if (turn === latest.current) { setValue(previous => previous === undefined ? null : previous); }
    }
  };
  React.useEffect(() => {
    setValue(undefined);
    run().catch(() => undefined);
    return () => { latest.current++; };
  }, deps);
  usePolling(run, REFRESH_MS);
  return value;
}

/** Opens the side panel, or goes to the Support Hub site if it isn't on this page. */
function goTo(services: ICardServices, target: { team?: TeamKey; request?: string }): void {
  if (!openPanel({ ...target, home: !target.team && !target.request })) {
    window.location.href = services.hub.getPanelUrl(target);
  }
}

const RequestsCard: React.FC<IInner> = ({ services, userEmail, settings, size, hint }) => {
  const live = useLive(async () => {
    const lists: ITrackedRequest[][] = await Promise.all(TEAMS.map(team => services.hub.getMyRequests(team)));
    let unread: string[] | undefined = getCachedUnread(userEmail);
    if (!unread) {
      unread = await findUnread(services.hub, userEmail);
      cacheUnread(userEmail, unread);
    }
    const picked = pickRequest(lists[0].concat(lists[1]), unread);
    const latest: IUpdate | undefined = picked.moment === 'news' ? (await services.hub.getUpdates(picked.request!).catch(() => []))[0] : undefined;
    return { ...picked, unread: unread.length, reply: latest && !latest.mine && latest.text.trim() ? latest : undefined };
  }, [services, userEmail]);
  if (!settings.trackRequests) {
    return hint('Support Hub isn’t set to keep requests, so there’s nothing to show here.');
  }
  if (!live) {
    return live === undefined ? null : hint('Requests couldn’t be loaded.');
  }
  const { request, reply, otherOpen, unread } = live;
  const common = { icon: 'list' as const, label: settings.requestsLabel, size, onClick: () => goTo(services, request ? { request: requestKey(request) } : {}) };
  if (!request) {
    return <Card {...common} title="You have nothing open" brief="We’re here if you need us" action="Get help"><p>If something isn’t working, we’re here to help.</p></Card>;
  }
  const team: string = teamAtStart(settings.teams, request.team);
  const others: React.ReactNode = otherOpen > 0 && <p className={styles.muted}>{otherOpen} other open {otherOpen === 1 ? 'request' : 'requests'}</p>;
  if (reply) {
    return (
      <Card {...common} person={reply.author} title={`${reply.author.split(/\s+/)[0]} replied to you`} brief={size === 'small' ? request.subject : `${request.subject}, ${ago(reply.created)}`}
        action={request.status === RESOLVED ? 'Read it' : 'Reply'} pill={{ text: `${unread} new`, tone: 'accent' }}>
        <p className={styles.quote}>“{shortText(reply.text, 140)}”</p>
      </Card>
    );
  }
  const moment: RequestMoment = live.moment === 'news' ? request.status === RESOLVED ? 'fixed' : 'open' : live.moment;
  const words: { title: string; brief: string; action: string; pill: { text: string; tone: Tone }; more?: React.ReactNode } = moment === 'waiting'
    ? { title: `${team} needs an answer from you`, brief: `${request.subject}, waiting since ${ago(request.modified)}`.replace(/since (.*) ago$/, 'for $1'), action: 'Answer now', pill: { text: 'Waiting for you', tone: 'wait' }, more: others }
    : moment === 'fixed'
      ? { title: `Fixed: ${request.subject}`, brief: `${team} closed it ${ago(request.modified)}`, action: 'See what they did', pill: { text: request.status, tone: 'go' }, more: others }
      : { title: request.status === 'New' ? `${team} has your request` : `${team} is working on it`, brief: `${request.subject}, updated ${ago(request.modified)}`, action: 'See progress',
          pill: { text: request.status, tone: request.status === 'New' ? 'new' : 'go' }, more: others };
  return <Card {...common} title={words.title} brief={words.brief} action={words.action} pill={words.pill}><p>{words.brief}</p>{words.more}</Card>;
};

const STATE_PILLS: Record<ServiceState, { text: string; tone: Tone }> = {
  Problem: { text: 'Problem', tone: 'wait' }, Planned: { text: 'Planned', tone: 'new' }, Working: { text: 'Working', tone: 'go' }
};

const StatusCard: React.FC<IInner> = ({ services, settings, size, hint, dark }) => {
  const [open, setOpen] = React.useState(false);
  const live = useLive(() => services.status.getServices(), [services]);
  if (!live?.length) {
    return live === undefined ? null : hint('There are no services yet. IT staff can add them in the Helpdesk, under Service status.');
  }
  const headline = (service: IService): string => service.headline || (service.state === 'Planned' ? `Planned work on ${service.name}` : `${service.name} has a problem`);
  const top: IService = live[0];
  const others: number = live.filter(service => service !== top && service.state !== 'Working').length;
  const working: boolean = top.state === 'Working';
  const card: Omit<ICardProps, 'children'> = {
    icon: 'pulse', label: 'Service status', size, onClick: () => setOpen(true), edge: working ? 'working' : top.state === 'Problem' ? 'problem' : undefined,
    title: working ? 'Everything is working' : headline(top), action: working ? 'See all services' : 'See the details',
    brief: working ? undefined : shortText(top.message, 60), pill: working ? { text: 'All working', tone: 'go' } : STATE_PILLS[top.state]
  };
  return (
    <>
      <Card {...card}>
        {working
          ? <p>{shortText(live.map(service => service.name).join(', '), 120)}</p>
          : <>{top.message && <p>{shortText(top.message, 140)}</p>}<p className={styles.muted}>{others ? `${others} other ${others === 1 ? 'thing' : 'things'} to know about` : 'Everything else is working'}</p></>}
      </Card>
      <Panel isOpen={open} isLightDismiss onDismiss={() => setOpen(false)} headerText="Service status" closeButtonAriaLabel="Close">
        <ul className={styles.services} style={dark}>
          {live.map(service => (
            <li key={service.id}>
              <div><strong>{service.name}</strong><span className={`${styles.pill} ${service.state === 'Problem' ? styles.wait : service.state === 'Planned' ? styles.new : styles.go}`}>{service.state}</span></div>
              {service.state !== 'Working' && <><p><strong>{headline(service)}</strong></p>{service.message && <p>{service.message}</p>}<span className={styles.muted}>Updated {ago(service.changed)}</span></>}
            </li>
          ))}
        </ul>
        <p className={styles.tell} style={dark}>Something else wrong? <a href={services.hub.getPanelUrl({ team: 'it' })} onClick={event => { event.preventDefault(); setOpen(false); goTo(services, { team: 'it' }); }}>Tell {settings.teams.it.name}</a></p>
      </Panel>
    </>
  );
};

/** The articles in the areas this person can open, most read first within each. */
async function loadArticles(knowledge: IKnowledgeService, only?: string): Promise<{ area: IArea; articles: IArticle[] }[]> {
  const areas: IArea[] = (await knowledge.getAreas()).filter(area => only ? area.key === only : !area.internal);
  return Promise.all(areas.map(async area => ({ area, articles: (await knowledge.getArticles(area)).filter(article => article.published) })));
}

async function mostRead(knowledge: IKnowledgeService, lists: { area: IArea; articles: IArticle[] }[]): Promise<IArticle[]> {
  const popular: IArticle[][] = await Promise.all(lists.map(async ({ area, articles }) => {
    const addresses: string[] = await knowledge.getMostRead(area).catch(() => []);
    return articles.filter(a => a.featured).concat(addresses.map(url => articles.filter(a => samePage(a.pageUrl, url))[0]).filter(Boolean));
  }));
  const newest: IArticle[] = lists.reduce<IArticle[]>((all, { articles }) => all.concat(articles), []).sort((a, b) => b.created.localeCompare(a.created));
  // SharePoint takes a few days to know what's popular, so new ones fill the gap.
  return popular.reduce((all, list) => all.concat(list), []).concat(newest).filter((a, index, list) => list.indexOf(a) === index);
}

const ArticleCard: React.FC<IInner> = ({ services, size, article: choice, heading, hint }) => {
  const live = useLive(async () => {
    const knowledge: IKnowledgeService = services.getKnowledge();
    const [areaKey, id] = choice.split('|');
    const lists = await loadArticles(knowledge, id ? areaKey : undefined);
    const all: IArticle[] = lists.reduce<IArticle[]>((list, { articles }) => list.concat(articles), []);
    const article: IArticle | undefined = id ? all.filter(a => String(a.id) === id)[0]
      : choice === 'newest' ? all.slice().sort((a, b) => b.created.localeCompare(a.created))[0] : (await mostRead(knowledge, lists))[0];
    if (!article) {
      return undefined;
    }
    const area: IArea = lists.filter(list => list.area.key === article.area)[0].area;
    const [helped, picture] = await Promise.all([
      knowledge.getHelped(area).then(votes => describeHelped(votes[article.id]), () => ''),
      size === 'wide' ? knowledge.getContent(area, article).then(page => firstPicture(page.canvas, area.siteUrl), () => '') : ''
    ]);
    return { article, helped, picture };
  }, [services, choice, size]);
  if (!live) {
    return hint(live === null ? 'The Knowledge Base couldn’t be loaded. It’s needed for this card.' : 'Loading the article, or there isn’t one to show yet.');
  }
  const { article, helped, picture } = live;
  return (
    <Card icon="book" label="Help article" size={size} title={heading || article.title} brief={helped || article.topic} action="Read it" href={article.url} picture={picture}>
      {article.summary && <p>{article.summary}</p>}
      {helped && <p className={styles.muted}>{helped}</p>}
    </Card>
  );
};

const PopularCard: React.FC<IInner> = ({ services, size, heading, hint }) => {
  const live = useLive(async () => {
    const knowledge: IKnowledgeService = services.getKnowledge();
    return { articles: (await mostRead(knowledge, await loadArticles(knowledge))).slice(0, size === 'wide' ? 5 : 3), url: knowledge.getPortalUrl() };
  }, [services, size]);
  if (!live?.articles.length) {
    return hint(live === null ? 'The Knowledge Base couldn’t be loaded. It’s needed for this card.' : 'Loading the articles, or there aren’t any to show yet.');
  }
  return (
    <Card icon="book" label="Knowledge Base" size={size} title={heading || 'Popular help articles'} brief={live.articles[0].title} action="See all help articles" href={live.url}>
      <ul className={styles.links}>{live.articles.map(a => <li key={`${a.area}-${a.id}`}><a href={a.url} data-interception="off">{a.title}</a></li>)}</ul>
    </Card>
  );
};

const TeamCard: React.FC<IInner> = ({ services, settings, card, size, heading, showTimes, hint }) => {
  const team: TeamKey = card === 'siteTeam' ? 'siteTeam' : 'it';
  const times = useLive<Partial<Record<TeamKey, ITypicalTime>>>(() => showTimes ? services.status.getTypicalTimes() : Promise.resolve({}), [services, showTimes]);
  const { name, sentenceName, description } = settings.teams[team];
  if (!settings.sites.some(site => !!site.teamEmails[team])) {
    return hint(`${name} doesn’t have an email address in Support Hub yet.`);
  }
  const usual: string = describeTime(times?.[team]);
  return (
    <Card icon={team === 'it' ? 'headset' : 'team'} label={name} size={size} brief={usual ? `Usually answered ${usual}` : description} onClick={() => goTo(services, { team })}
      title={heading || (size === 'small' ? name : team === 'it' ? 'Something not working?' : 'Something broken in your room?')} action={team === 'it' ? `Get help from ${sentenceName}` : `Tell ${sentenceName}`}>
      <p>{description}. You can follow it here too.</p>
      {usual && <p className={styles.muted}>Usually answered {usual}</p>}
    </Card>
  );
};

const HelpdeskCard: React.FC<IInner> = ({ services, size, hint }) => {
  const live = useLive(async () => {
    const teams: TeamKey[] = await services.hub.getMyTeams();
    const queues = await Promise.all(teams.map(team => services.hub.getQueue(team, false)));
    return { teams, open: queues.reduce<IDeskRequest[]>((all, queue) => all.concat(queue.requests), []) };
  }, [services]);
  if (!live?.teams.length) {
    return hint('Only IT Support and the Site Team see this card. Everyone else sees nothing here.');
  }
  const { open } = live;
  const free: IDeskRequest[] = open.filter(r => !r.assignedTo);
  const oldest: IDeskRequest | undefined = free.slice().sort((a, b) => new Date(a.created).getTime() - new Date(b.created).getTime())[0];
  const replies: number = open.filter(r => r.newReply).length;
  return (
    <Card icon="list" label="Helpdesk" size={size} title={free.length ? `${free.length} not assigned` : open.length ? 'Everything is assigned' : 'Nothing is open'} brief={`${open.length} open, ${replies} new ${replies === 1 ? 'reply' : 'replies'}`}
      action="Open the Helpdesk" href={services.hub.getHelpdeskUrl()} pill={{ text: 'Only staff see this', tone: 'new' }}>
      <div className={styles.numbers}>
        <div><strong>{open.length}</strong><span>Open</span></div>
        <div><strong>{replies}</strong><span>New {replies === 1 ? 'reply' : 'replies'}</span></div>
      </div>
      {oldest && <p>Waiting longest: {shortText(oldest.subject, 60)}, sent {ago(oldest.created)}</p>}
    </Card>
  );
};

const KINDS: Record<CardKind, React.FC<IInner>> = {
  requests: RequestsCard, status: StatusCard, article: ArticleCard, popular: PopularCard, it: TeamCard, siteTeam: TeamCard, helpdesk: HelpdeskCard
};

export const SupportCard: React.FC<ISupportCardProps> = props => {
  // Not kept open, so that it uses the settings another card has just read.
  const hub = useHub(props.services.hub, props.userEmail, false, false);
  const { settings, theme } = hub;
  const Inner: React.FC<IInner> = KINDS[props.card] || RequestsCard;
  const hint = (text: string): React.ReactElement | null => props.editing ? <div className={styles.hint}>{text}</div> : null;
  const needsHub: boolean = props.card !== 'article' && props.card !== 'popular';
  return (
    <ThemeProvider theme={theme.fluent} applyTo="none">
      <div className={styles.holder} style={theme.vars}>
        {settings && (needsHub && hub.settingsFailed
          ? hint('Support Hub couldn’t be loaded. It’s needed for this card.')
          : <Inner key={props.card} {...props} settings={settings} hint={hint} dark={theme.vars} />)}
      </div>
    </ThemeProvider>
  );
};
