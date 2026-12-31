import * as React from 'react';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import styles from './Knowledge.module.scss';
import { CHANNEL } from '../channel';
import { Icon } from '../components/Icons';
import { useHub } from '../components/useHub';
import { usePolling } from '../components/usePolling';
import { findArticles, samePage, type IArea, type IArticle, type ITopic } from '../services/IKnowledgeService';
import { DEFAULT_SETTINGS, explainLoadError, type ISupportHubService } from '../services/ISupportHubService';
import type { IKnowledgeAdminService } from '../services/KnowledgeAdminService';
import { ArticleView } from './ArticleView';
import { Manage, NewArticle } from './Manage';
import { SearchBox } from './SearchBox';
import { Settings } from './Settings';
import { ContactButton, contactName, Decision, formatDay, heroColour } from './shared';

export interface IPortalProps {
  service: IKnowledgeAdminService;
  hub: ISupportHubService;
  userName: string;
  userEmail: string;
  version: string;
}

type View = 'home' | 'article' | 'topic' | 'search' | 'articles' | 'approvals' | 'settings';
interface IPlace {
  view: View;
  topic?: number;
  article?: number;
  /** An article beside SharePoint's editor. */
  preview?: boolean;
  text?: string;
}

const REFRESH_MS: number = 60 * 1000;
const NEW_FOR_MS: number = 14 * 24 * 60 * 60 * 1000;
const ON_HOME: number = 5;
const VIEWS: View[] = ['home', 'topic', 'search', 'articles', 'approvals', 'settings'];

function readAddress(): IPlace & { area: string; isNew: boolean; title: string } {
  const query: URLSearchParams = new URLSearchParams(window.location.search);
  const view: View = query.get('view') as View;
  const article: number = Number(query.get('article')) || 0;
  return {
    area: query.get('area') || '', view: article ? 'article' : VIEWS.indexOf(view) !== -1 ? view : 'home', article: article || undefined, preview: !!article && query.get('preview') === '1', topic: Number(query.get('topic')) || undefined,
    text: query.get('q') || undefined, isNew: query.get('new') === '1', title: query.get('title') || ''
  };
}

/** Keeps the address up to date, so that refreshing or sharing it comes back to the same place. */
function writeAddress(area: string, place: IPlace): void {
  const url: URL = new URL(window.location.href);
  ['area', 'view', 'topic', 'article', 'preview', 'q', 'new', 'title'].forEach(name => url.searchParams.delete(name));
  url.searchParams.set('area', area);
  if (place.article) { url.searchParams.set('article', String(place.article)); } else if (place.view !== 'home') { url.searchParams.set('view', place.view); }
  if (place.topic) { url.searchParams.set('topic', String(place.topic)); }
  if (place.preview) { url.searchParams.set('preview', '1'); }
  if (place.text) { url.searchParams.set('q', place.text); }
  window.history.replaceState(window.history.state, '', url.href);
}

const ArticleList: React.FC<{ articles: IArticle[]; describe: (article: IArticle) => string }> = ({ articles, describe }) => (
  <ul className={styles.list}>
    {articles.map(article => <li key={article.id}><a href={article.url} data-interception="off">{article.title}</a><span className={styles.small}>{describe(article)}</span></li>)}
  </ul>
);

export const Portal: React.FC<IPortalProps> = ({ service, hub: hubService, userName, userEmail, version }) => {
  const hub = useHub(hubService, userEmail, true, false);
  const settings = hub.settings || DEFAULT_SETTINGS;
  const { theme } = hub;
  const start = React.useRef(readAddress()).current;
  const [areas, setAreas] = React.useState<IArea[]>();
  const [areaKey, setAreaKey] = React.useState(start.area);
  const [place, setPlace] = React.useState<IPlace>(start);
  const [typed, setTyped] = React.useState(start.text || '');
  const [data, setData] = React.useState<{ area: string; articles: IArticle[]; topics: ITopic[] }>();
  const [mostRead, setMostRead] = React.useState<string[]>([]);
  const [inside, setInside] = React.useState<string[]>();
  const [writing, setWriting] = React.useState(start.isNew);
  const [message, setMessage] = React.useState('');
  const [error, setError] = React.useState('');
  const area: IArea | undefined = areas && (areas.filter(a => a.key.toLowerCase() === areaKey.toLowerCase())[0] || areas[0]);
  const latestArea = React.useRef<string>();
  latestArea.current = area?.key;

  const loadAreas = React.useCallback(async (): Promise<void> => {
    try { setAreas(await service.getAreas()); setError(''); } catch (reason) { setError(explainLoadError(reason)); }
  }, [service]);
  React.useEffect(() => { loadAreas().catch(() => undefined); }, [loadAreas]);

  const load = React.useCallback(async (): Promise<void> => {
    if (!area) {
      return;
    }
    try {
      const [articles, topics] = await Promise.all([service.getArticles(area, false), service.getTopics(area)]);
      if (latestArea.current !== area.key) {
        return;
      }
      setData({ area: area.key, articles, topics });
      setError('');
      if (area.canWrite) {
        // Someone can send an article for approval from SharePoint's own page, which doesn't email anyone.
        for (const article of articles.filter(a => a.status === 'Waiting for approval')) {
          const note: string | undefined = await service.tellApprovers(area, article).catch(() => undefined);
          if (note) { setMessage(note); }
        }
      }
    } catch (reason) {
      if (latestArea.current === area.key) { setError(explainLoadError(reason)); }
    }
  }, [service, area]);
  React.useEffect(() => {
    load().catch(() => undefined);
    setMostRead([]);
    if (area) { service.getMostRead(area).then(found => { if (latestArea.current === area.key) { setMostRead(found); } }, () => undefined); }
  }, [service, area, load]);
  usePolling(load, REFRESH_MS, !!area);
  // For the intranet cards, which readers see. Once for each visit is often enough.
  React.useEffect(() => { if (area?.canWrite) { service.publishVotes(area).catch(() => undefined); } }, [service, area?.key]);

  React.useEffect(() => { if (area) { writeAddress(area.key, place); } }, [area?.key, place]);
  React.useEffect(() => {
    let current: boolean = true;
    setInside(undefined);
    if (area && place.view === 'search' && place.text) {
      service.searchInside(area, place.text).then(found => { if (current) { setInside(found); } }, () => { if (current) { setInside([]); } });
    }
    return () => { current = false; };
  }, [service, area, place]);

  const go = (next: IPlace): void => {
    setPlace(next);
    setMessage('');
    if (next.view !== 'search') { setTyped(''); }
  };
  const switchArea = (key: string): void => { setAreaKey(key); setWriting(false); go({ view: 'home' }); };

  const ready = data && area && data.area === area.key ? data : undefined;
  const all: IArticle[] = ready?.articles || [];
  const articles: IArticle[] = React.useMemo(() => all.filter(a => a.published), [ready]);
  const waiting: IArticle[] = all.filter(a => a.status === 'Waiting for approval');
  const topicAndSummary = (a: IArticle): string => [a.topic, a.summary].filter(Boolean).join('. ');

  const renderHome = (topics: ITopic[]): React.ReactElement => {
    const used: ITopic[] = topics.filter(t => articles.some(a => a.topicId === t.id));
    const popular: IArticle[] = articles.filter(a => a.featured)
      .concat(mostRead.map(url => articles.filter(a => samePage(a.pageUrl, url))[0]).filter(Boolean))
      .filter((a, index, list) => list.indexOf(a) === index).slice(0, ON_HOME);
    const isNew = (a: IArticle): boolean => Date.now() - new Date(a.created).getTime() < NEW_FOR_MS;
    const recent: IArticle[] = articles.slice().sort((a, b) => b.modified.localeCompare(a.modified)).slice(0, ON_HOME);
    if (!articles.length) {
      return <p className={styles.muted}>There are no articles here yet.</p>;
    }
    return (
      <>
        {used.length > 0 && (
          <>
            <h2>Browse by topic</h2>
            <div className={styles.topics}>
              {used.map(topic => {
                const count: number = articles.filter(a => a.topicId === topic.id).length;
                return (
                  <button type="button" key={topic.id} className={styles.topic} onClick={() => go({ view: 'topic', topic: topic.id })}>
                    <strong>{topic.name}</strong>
                    <span className={styles.small}>{topic.description && `${topic.description.replace(/\.$/, '')}. `}{count} {count === 1 ? 'article' : 'articles'}</span>
                  </button>
                );
              })}
            </div>
          </>
        )}
        <div className={styles.two}>
          {popular.length > 0 && <div><h2>Popular</h2><ArticleList articles={popular} describe={a => a.topic} /></div>}
          <div><h2>New and updated</h2><ArticleList articles={recent} describe={a => isNew(a) ? `New, ${formatDay(a.created)}` : `Updated ${formatDay(a.modified)}`} /></div>
        </div>
      </>
    );
  };

  const renderSearch = (): React.ReactElement => {
    const found: IArticle[] = findArticles(articles, place.text || '');
    const more: IArticle[] = (inside || []).map(url => articles.filter(a => samePage(a.pageUrl, url))[0]).filter((a, index, list) => a && list.indexOf(a) === index && found.indexOf(a) === -1);
    return (
      <>
        <button type="button" className={styles.back} onClick={() => go({ view: 'home' })}><Icon name="back" size={16} /> {area!.name}</button>
        <h2 aria-live="polite">Results for “{place.text}”</h2>
        <ArticleList articles={found.concat(more)} describe={topicAndSummary} />
        {!inside && <Spinner label="Looking inside articles…" />}
        {inside && !found.length && !more.length && <p className={styles.muted}>Nothing found. Try fewer or different words.</p>}
      </>
    );
  };

  const renderTopic = (topics: ITopic[]): React.ReactElement => (
    <>
      <button type="button" className={styles.back} onClick={() => go({ view: 'home' })}><Icon name="back" size={16} /> {area!.name}</button>
      <h2>{topics.filter(t => t.id === place.topic)[0]?.name || 'Articles'}</h2>
      <ArticleList articles={articles.filter(a => a.topicId === place.topic).sort((a, b) => a.title.localeCompare(b.title))} describe={a => a.summary} />
    </>
  );

  const renderApprovals = (current: IArea): React.ReactElement => (
    <>
      <h2>Waiting for approval</h2>
      {!waiting.length && <p className={styles.muted}>{current.needsApproval ? 'Nothing is waiting.' : 'Articles in this area don’t need approval. An owner can change that in Settings.'}</p>}
      {waiting.map(article => (
        <section key={`${article.id} ${article.version}`} className={styles.approval}>
          <div>
            <h3>{article.title}</h3>
            <span className={styles.small}>{article.published ? 'Changes to a published article' : 'New article'}, sent by {article.editor} {formatDay(article.modified)}{article.topic && `, in ${article.topic}`}</span>
          </div>
          {article.summary && <p>{article.summary}</p>}
          <div><a href={article.url} target="_blank" rel="noopener noreferrer">Read the article</a></div>
          <Decision service={service} area={current} article={article} onDone={text => { load().then(() => setMessage(text), () => undefined); }} />
        </section>
      ))}
    </>
  );

  const renderArticle = (current: IArea): React.ReactElement => {
    const article: IArticle | undefined = all.filter(a => a.id === place.article)[0];
    return article
      ? <ArticleView service={service} area={current} article={article} articles={all} settings={settings} preview={!!place.preview && current.canWrite} onHome={() => go({ view: 'home' })}
          onTopic={() => go({ view: 'topic', topic: article.topicId })} onChanged={async text => { await load(); setMessage(text); }} />
      : <p>This article isn’t here any more, or you can’t open it. <button type="button" className={styles.linkButton} onClick={() => go({ view: 'home' })}>Back to {current.name}</button></p>;
  };

  const renderView = (current: IArea, { topics }: { topics: ITopic[] }): React.ReactElement => {
    if (place.view === 'article') {
      return renderArticle(current);
    }
    if (place.view === 'articles' && current.canWrite) {
      return <Manage service={service} area={current} topics={topics} articles={all} onNew={() => setWriting(true)} onChanged={async text => { await load(); setMessage(text); }} />;
    }
    if (place.view === 'approvals' && current.canApprove) {
      return renderApprovals(current);
    }
    if (place.view === 'settings' && current.canManage) {
      return <Settings key={current.key} service={service} hub={hubService} area={current} waiting={waiting.length} onChanged={loadAreas}
        accent={String((theme.vars as Record<string, string>)['--hub-accent'])} />;
    }
    return place.view === 'search' && place.text ? renderSearch() : place.view === 'topic' ? renderTopic(topics) : renderHome(topics);
  };

  const tab = (view: View, text: string, count: number = 0): React.ReactElement => (
    <button type="button" className={styles.tab} aria-current={place.view === view ? 'page' : undefined} onClick={() => go({ view })}>
      {text}{count > 0 && <span className={styles.count} aria-label={`${count} waiting`}>{count}</span>}
    </button>
  );
  const forStaff: boolean = ['articles', 'approvals', 'settings'].indexOf(place.view) !== -1 && !!area && (area.canWrite || area.canApprove || area.canManage);

  return (
    <ThemeProvider theme={theme.fluent} applyTo="none">
      <div className={styles.portal} style={theme.vars}>
        <header className={styles.header}>
          {settings.logoUrl && <img className={`${styles.logo} ${theme.dark ? styles.logoOnDark : ''}`} src={settings.logoUrl} alt={settings.organisationName} />}
          <div role="navigation" className={styles.tabs} aria-label="Areas">
            {(areas || []).map(a => (
              <button type="button" key={a.key} className={styles.tab} aria-current={a.key === area?.key ? 'page' : undefined} onClick={() => switchArea(a.key)}>{a.name}</button>
            ))}
          </div>
          {area && !place.preview && (
            <div role="navigation" className={styles.staffLinks} aria-label="For staff">
              {area.canWrite && tab('articles', 'Articles')}
              {area.canApprove && (area.needsApproval || waiting.length > 0) && tab('approvals', 'Approvals', waiting.length)}
              {area.canManage && tab('settings', 'Settings')}
            </div>
          )}
          <button type="button" className={styles.iconButton} onClick={hub.toggleDark}
            title={theme.dark ? 'Use light mode' : 'Use dark mode'} aria-label={theme.dark ? 'Use light mode' : 'Use dark mode'}>
            <Icon name={theme.dark ? 'sun' : 'moon'} />
          </button>
        </header>

        {area && !forStaff && (
          <div className={`${styles.hero} ${place.view === 'home' ? '' : styles.heroSmall}`} style={{ background: heroColour(area, String((theme.vars as Record<string, string>)['--hub-accent'])) }}>
            {place.view === 'home' && <h1>{area.welcome.replace(/\{first name\}/gi, userName.trim().split(/\s+/)[0])}</h1>}
            {place.view === 'home' && area.intro && <p>{area.intro}</p>}
            <SearchBox articles={articles} value={typed} onChange={setTyped} onSearch={text => go({ view: 'search', text })} />
          </div>
        )}
        <div className={styles.content}>
          {message && <MessageBar messageBarType={MessageBarType.info} onDismiss={() => setMessage('')}>{message}</MessageBar>}
          {error && <MessageBar messageBarType={MessageBarType.error}>The Knowledge Base couldn’t be loaded. {error}</MessageBar>}
          {!error && (!areas || (area && !ready)) && <Spinner label="Loading…" />}
          {areas?.length === 0 && <p>There’s nothing here that you can open yet.</p>}
          {area && ready && renderView(area, ready)}
          {area && ready && !forStaff && (area.team || area.contact) && (
            <div className={styles.contact}>
              <span><strong>Can’t find what you need?</strong> {contactName(area, settings)} can help.</span>
              <ContactButton area={area} settings={settings} primary />
            </div>
          )}
        </div>
        {area && ready && writing && area.canWrite && (
          <NewArticle service={service} area={area} topics={ready.topics} title={start.title} onClose={() => setWriting(false)} />
        )}
        <footer className={styles.footer}>
          {CHANNEL} version {version}. Developed by <a href="https://www.farnworth.org.uk" target="_blank" rel="noopener noreferrer">Zak Farnworth</a>
        </footer>
      </div>
    </ThemeProvider>
  );
};
