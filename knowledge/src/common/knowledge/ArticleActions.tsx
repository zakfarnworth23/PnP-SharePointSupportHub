import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import styles from './Knowledge.module.scss';
import type { IArea, IArticle } from '../services/IKnowledgeService';
import { explainLoadError, type IHubSettings } from '../services/ISupportHubService';
import type { IKnowledgeAdminService } from '../services/KnowledgeAdminService';
import { readStored, store } from '../services/unread';
import { ContactButton, Decision } from './shared';

export interface IArticlePartProps {
  service: IKnowledgeAdminService;
  area: IArea;
  article: IArticle;
}

/** For the people who write and approve: where an article has got to, and what to do next. */
export const ArticleStatusBox: React.FC<IArticlePartProps & { onChanged: (message: string) => Promise<void> }> = ({ service, area, article, onChanged }) => {
  const [sentBack, setSentBack] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  React.useEffect(() => {
    let current: boolean = true;
    setSentBack('');
    if (article.status === 'Sent back') {
      service.getLog(area).then(log => {
        if (current) { setSentBack(log.filter(e => e.articleId === article.id && e.action === 'Sent back')[0]?.comment || ''); }
      }, () => undefined);
    }
    return () => { current = false; };
  }, [service, area.key, article.id, article.status]);

  const publish = async (): Promise<void> => {
    setBusy(true);
    setError('');
    try {
      const note: string | undefined = await service.publish(area, article);
      await onChanged(note || (area.needsApproval ? 'Sent for approval.' : 'Published.'));
    } catch (reason) {
      setError(`That didn’t work. ${explainLoadError(reason)}`);
    }
    setBusy(false);
  };
  if (article.status === 'Published' || !(area.canWrite || area.canApprove)) {
    return null;
  }
  return (
    <div className={styles.status}>
      <div>
        <h3>{article.status}</h3>
        <span className={styles.small}>{article.published ? 'Readers still see the last published version.' : 'Readers can’t see this yet.'}</span>
      </div>
      {sentBack && <p>{sentBack}</p>}
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      {article.status === 'Waiting for approval'
        ? area.canApprove && <Decision key={article.version} service={service} area={area} article={article} onDone={text => { onChanged(text).catch(() => undefined); }} />
        : area.canWrite && <div><PrimaryButton text={busy ? 'Sending…' : area.needsApproval ? 'Send for approval' : 'Publish'} disabled={busy} onClick={() => { publish().catch(() => undefined); }} /></div>}
    </div>
  );
};

export const DidItHelp: React.FC<IArticlePartProps & { settings: IHubSettings; preview?: boolean }> = ({ service, area, article, settings, preview }) => {
  const key: string = `support-hub-helped:${area.siteUrl}:${article.id}`;
  const [vote, setVote] = React.useState<'yes' | 'no' | undefined>(() => preview ? undefined : readStored<'yes' | 'no'>(() => localStorage, key));
  const answer = (helped: boolean): void => {
    setVote(helped ? 'yes' : 'no');
    store(() => localStorage, key, helped ? 'yes' : 'no');
    service.vote(area, article, helped).catch(() => undefined);
  };
  return (
    <div className={styles.actions} role="group" aria-label="Did this help?">
      {vote === undefined && <><strong>Did this help?</strong><DefaultButton text="Yes" disabled={preview} onClick={() => answer(true)} /><DefaultButton text="No" disabled={preview} onClick={() => answer(false)} /></>}
      {vote === 'yes' && <span role="status">Thanks for telling us.</span>}
      {vote === 'no' && <><span role="status">Sorry about that.</span><ContactButton area={area} settings={settings} /></>}
    </div>
  );
};

/** Others on the same topic. */
export const relatedTo = (article: IArticle, all: IArticle[]): IArticle[] =>
  all.filter(a => a.published && a.id !== article.id && !!article.topicId && a.topicId === article.topicId).slice(0, 5);
