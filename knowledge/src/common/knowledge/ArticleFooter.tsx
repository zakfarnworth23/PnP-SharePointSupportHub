import * as React from 'react';
import { MessageBar } from '@fluentui/react/lib/MessageBar';
import { ThemeProvider } from '@fluentui/react/lib/Theme';
import styles from './Knowledge.module.scss';
import { useHub } from '../components/useHub';
import { usePolling } from '../components/usePolling';
import type { IArea, IArticle } from '../services/IKnowledgeService';
import { DEFAULT_SETTINGS, type ISupportHubService } from '../services/ISupportHubService';
import type { IKnowledgeAdminService } from '../services/KnowledgeAdminService';
import { ArticleStatusBox, DidItHelp } from './ArticleActions';

export interface IArticleFooterProps {
  service: IKnowledgeAdminService;
  hub: ISupportHubService;
  userEmail: string;
  siteUrl: string;
  /** The page's number in its library, or 0 before it has one. */
  pageId: number;
  editing: boolean;
}

/**
 * At the bottom of an article's own SharePoint page, which is where it's written. Readers are taken to the portal, unless they
 * came from there to see something it can't show.
 */
export const ArticleFooter: React.FC<IArticleFooterProps> = ({ service, hub: hubService, userEmail, siteUrl, pageId, editing }) => {
  const hub = useHub(hubService, userEmail, true, false);
  const settings = hub.settings || DEFAULT_SETTINGS;
  const [found, setFound] = React.useState<{ area: IArea; article?: IArticle }>();
  const [message, setMessage] = React.useState('');

  const load = React.useCallback(async (): Promise<void> => {
    const area: IArea | undefined = (await service.getAreas()).filter(a => a.siteUrl.toLowerCase() === siteUrl.replace(/\/+$/, '').toLowerCase())[0];
    if (!area) {
      return;
    }
    const article: IArticle | undefined = (await service.getArticles(area, false)).filter(a => a.id === pageId)[0];
    if (article && !area.canWrite && !area.canApprove && new URLSearchParams(window.location.search).get('full') !== '1') {
      window.location.replace(article.url);
      return;
    }
    setFound({ area, article });
    if (article && area.canWrite) {
      const note: string | undefined = await service.tellApprovers(area, article);
      if (note) { setMessage(note); }
    }
  }, [service, siteUrl, pageId]);
  React.useEffect(() => { if (!editing) { load().catch(() => undefined); } }, [load, editing]);
  // SharePoint shows the page again before it has finished sending it for approval.
  usePolling(load, 15000, !editing && !!found?.area.canWrite && found.article?.status !== 'Published');

  if (editing) {
    return (
      <div className={styles.footerPart} style={hub.theme.vars}>
        <p className={styles.muted}>Readers see this article in the Knowledge Base, with its contents and related articles at the side. Keep this at the bottom.</p>
      </div>
    );
  }
  if (!found?.article) {
    return null;
  }
  const { area, article } = found;
  const isStaff: boolean = area.canWrite || area.canApprove;
  return (
    <ThemeProvider theme={hub.theme.fluent} applyTo="none">
      <div className={styles.footerPart} style={hub.theme.vars}>
        {message && <MessageBar onDismiss={() => setMessage('')}>{message}</MessageBar>}
        <ArticleStatusBox service={service} area={area} article={article} onChanged={async text => { await load(); setMessage(text); }} />
        {!isStaff && <DidItHelp service={service} area={area} article={article} settings={settings} />}
        <div><a href={article.url} data-interception="off">{isStaff ? 'See it as readers do, in the Knowledge Base' : 'Back to the Knowledge Base'}</a></div>
      </div>
    </ThemeProvider>
  );
};
