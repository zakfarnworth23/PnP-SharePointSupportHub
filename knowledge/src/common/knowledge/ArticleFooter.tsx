import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { MessageBar } from '@fluentui/react/lib/MessageBar';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import styles from './Knowledge.module.scss';
import { useHub } from '../components/useHub';
import { usePolling } from '../components/usePolling';
import type { IArea, IArticle } from '../services/IKnowledgeService';
import { DEFAULT_SETTINGS, explainLoadError, type ISupportHubService } from '../services/ISupportHubService';
import type { IKnowledgeAdminService } from '../services/KnowledgeAdminService';
import { readStored, store } from '../services/unread';
import { ContactButton, Decision } from './shared';

export interface IArticleFooterProps {
  service: IKnowledgeAdminService;
  hub: ISupportHubService;
  userEmail: string;
  siteUrl: string;
  /** The page's number in its library, or 0 before it has one. */
  pageId: number;
  editing: boolean;
}

const MOST_RELATED: number = 4;

/** At the bottom of every article: did this help, related articles, and approving it. */
export const ArticleFooter: React.FC<IArticleFooterProps> = ({ service, hub: hubService, userEmail, siteUrl, pageId, editing }) => {
  const hub = useHub(hubService, userEmail, true, false);
  const settings = hub.settings || DEFAULT_SETTINGS;
  const [found, setFound] = React.useState<{ area: IArea; article?: IArticle; others: IArticle[] }>();
  const [sentBack, setSentBack] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [message, setMessage] = React.useState('');
  const voteKey: string = `support-hub-helped:${siteUrl}:${pageId}`;
  const [vote, setVote] = React.useState<'yes' | 'no' | undefined>(() => readStored<'yes' | 'no'>(() => localStorage, voteKey));

  const load = React.useCallback(async (): Promise<void> => {
    const area: IArea | undefined = (await service.getAreas()).filter(a => a.siteUrl.toLowerCase() === siteUrl.replace(/\/+$/, '').toLowerCase())[0];
    if (!area) {
      return;
    }
    const all: IArticle[] = await service.getArticles(area, false);
    const article: IArticle | undefined = all.filter(a => a.id === pageId)[0];
    setFound({ area, article, others: all.filter(a => a.published && a.id !== pageId && !!article?.topicId && a.topicId === article.topicId).slice(0, MOST_RELATED) });
    if (article && area.canWrite) {
      const note: string | undefined = await service.tellApprovers(area, article);
      if (note) { setMessage(note); }
      if (article.status === 'Sent back') {
        setSentBack((await service.getLog(area)).filter(e => e.articleId === article.id && e.action === 'Sent back')[0]?.comment || '');
      }
    }
  }, [service, siteUrl, pageId]);
  React.useEffect(() => { if (!editing) { load().catch(() => undefined); } }, [load, editing]);
  // SharePoint shows the page again before it has finished sending it for approval.
  usePolling(load, 15000, !editing && !!found?.area.canWrite && found.article?.status !== 'Published');

  if (editing) {
    return (
      <div className={styles.footerPart} style={hub.theme.vars}>
        <p className={styles.muted}>Readers see “Did this help?” and related articles here. Keep this at the bottom of the article.</p>
      </div>
    );
  }
  if (!found?.article) {
    return null;
  }
  const { area, article, others } = found;
  const answer = (helped: boolean): void => {
    setVote(helped ? 'yes' : 'no');
    store(() => localStorage, voteKey, helped ? 'yes' : 'no');
    service.vote(area, article, helped).catch(() => undefined);
  };
  const publish = async (): Promise<void> => {
    setBusy(true);
    setMessage('');
    try {
      const note: string | undefined = await service.publish(area, article);
      await load();
      setMessage(note || (area.needsApproval ? 'Sent for approval.' : 'Published.'));
    } catch (reason) {
      setMessage(`That didn’t work. ${explainLoadError(reason)}`);
    }
    setBusy(false);
  };
  const isStaff: boolean = area.canWrite || area.canApprove;

  return (
    <ThemeProvider theme={hub.theme.fluent} applyTo="none">
      <div className={styles.footerPart} style={hub.theme.vars}>
        {message && <MessageBar onDismiss={() => setMessage('')}>{message}</MessageBar>}
        {isStaff && article.status !== 'Published' && (
          <div className={styles.status}>
            <div>
              <h3>{article.status}</h3>
              <span className={styles.small}>{article.published ? 'Readers still see the last published version.' : 'Readers can’t see this yet.'}</span>
            </div>
            {sentBack && article.status === 'Sent back' && <p>{sentBack}</p>}
            {article.status === 'Waiting for approval'
              ? area.canApprove && <Decision key={article.version} service={service} area={area} article={article} onDone={text => { load().then(() => setMessage(text), () => undefined); }} />
              : area.canWrite && <div><PrimaryButton text={busy ? 'Sending…' : area.needsApproval ? 'Send for approval' : 'Publish'} disabled={busy} onClick={() => { publish().catch(() => undefined); }} /></div>}
          </div>
        )}
        {article.published && <div className={styles.actions} role="group" aria-label="Did this help?">
          {vote === undefined && <><strong>Did this help?</strong><DefaultButton text="Yes" onClick={() => answer(true)} /><DefaultButton text="No" onClick={() => answer(false)} /></>}
          {vote === 'yes' && <span role="status">Thanks for telling us.</span>}
          {vote === 'no' && <><span role="status">Sorry about that.</span><ContactButton area={area} settings={settings} /></>}
        </div>}
        {others.length > 0 && (
          <div>
            <h3>Related articles</h3>
            <ul className={styles.list}>{others.map(a => <li key={a.id}><a href={a.url}>{a.title}</a></li>)}</ul>
          </div>
        )}
        <div><a href={service.getPortalUrl({ area: area.key })}>More from {area.name}</a></div>
      </div>
    </ThemeProvider>
  );
};
