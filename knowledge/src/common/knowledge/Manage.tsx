import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { TextField } from '@fluentui/react/lib/TextField';
import styles from './Knowledge.module.scss';
import { formatDay, renderCaret } from './shared';
import type { ArticleStatus, IArea, IArticle, ITopic } from '../services/IKnowledgeService';
import { explainLoadError } from '../services/ISupportHubService';
import type { IKnowledgeAdminService, ILogEntry } from '../services/KnowledgeAdminService';

interface IAreaProps {
  service: IKnowledgeAdminService;
  area: IArea;
  topics: ITopic[];
}

export const NewArticle: React.FC<IAreaProps & { title?: string; onClose: () => void }> = ({ service, area, topics, title: suggested = '', onClose }) => {
  const [title, setTitle] = React.useState(suggested);
  const [topicId, setTopicId] = React.useState(0);
  const [templates, setTemplates] = React.useState<{ id: number; name: string }[]>();
  const [templateId, setTemplateId] = React.useState<number>();
  const [required, setRequired] = React.useState(false);
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  React.useEffect(() => {
    service.getTemplates(area).then(found => { setTemplates(found); setTemplateId(found[0]?.id || 0); }, () => { setTemplates([]); setTemplateId(0); });
  }, [service, area]);

  const create = async (): Promise<void> => {
    if (!title.trim() || (topics.length && !topicId)) {
      setRequired(true);
      return;
    }
    setBusy(true);
    setError('');
    try {
      window.location.href = await service.createArticle(area, { title: title.trim(), topicId, templateId: templateId || 0 });
    } catch (reason) {
      setError(`The article couldn’t be created. ${explainLoadError(reason)}`);
      setBusy(false);
    }
  };
  return (
    <Dialog hidden={false} onDismiss={busy ? undefined : onClose} minWidth={420} dialogContentProps={{ type: DialogType.normal, title: `New article in ${area.name}` }}>
      <div className={styles.form}>
        <TextField label="Title" required maxLength={150} autoFocus value={title} disabled={busy} placeholder="For example: Connect a laptop to the Wi-Fi"
          errorMessage={required && !title.trim() ? 'Enter a title.' : undefined} onChange={(_, value) => setTitle(value || '')} />
        {topics.length > 0 && (
          <Dropdown label="Topic" required placeholder="Choose a topic" options={topics.map(t => ({ key: t.id, text: t.name }))} selectedKey={topicId || null} disabled={busy}
            onRenderCaretDown={renderCaret} errorMessage={required && !topicId ? 'Choose a topic.' : undefined} onChange={(_, option) => setTopicId(Number(option?.key))} />
        )}
        <Dropdown label="Template" options={(templates || []).concat({ id: 0, name: 'Blank page' }).map(t => ({ key: t.id, text: t.name }))}
          placeholder="Loading…" selectedKey={templateId === undefined ? null : templateId} disabled={busy || !templates} onRenderCaretDown={renderCaret}
          onChange={(_, option) => setTemplateId(Number(option?.key))} />
        {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      </div>
      <DialogFooter>
        <PrimaryButton text={busy ? 'Creating…' : 'Create and start writing'} disabled={busy || !templates} onClick={() => { create().catch(() => undefined); }} />
        <DefaultButton text="Cancel" disabled={busy} onClick={onClose} />
      </DialogFooter>
    </Dialog>
  );
};

const ALL: string = 'All articles';
const STATUSES: ArticleStatus[] = ['Draft', 'Sent back', 'Waiting for approval', 'Published'];

export interface IManageProps extends IAreaProps {
  articles: IArticle[];
  onNew: () => void;
  onChanged: (message: string) => Promise<void>;
}

/** Every article in an area, for the people who write them. */
export const Manage: React.FC<IManageProps> = ({ service, area, articles, onNew, onChanged }) => {
  const [show, setShow] = React.useState(ALL);
  const [busy, setBusy] = React.useState(0);
  const [error, setError] = React.useState('');
  const [log, setLog] = React.useState<ILogEntry[]>([]);
  const [votes, setVotes] = React.useState<Record<number, { yes: number; no: number }>>({});
  React.useEffect(() => {
    service.getLog(area).then(setLog, () => undefined);
    service.getVotes(area).then(setVotes, () => undefined);
  }, [service, area, articles]);

  const publish = async (article: IArticle): Promise<void> => {
    setBusy(article.id);
    setError('');
    try {
      const note: string | undefined = await service.publish(area, article);
      await onChanged(note || `“${article.title}” has been ${area.needsApproval ? 'sent for approval' : 'published'}.`);
    } catch (reason) {
      setError(`“${article.title}” couldn’t be ${area.needsApproval ? 'sent' : 'published'}. Close it if it’s open for editing, then try again. ${explainLoadError(reason)}`);
    }
    setBusy(0);
  };
  const reason = (article: IArticle): string => article.status !== 'Sent back' ? ''
    : log.filter(e => e.articleId === article.id && e.action === 'Sent back')[0]?.comment || '';
  const shown: IArticle[] = articles.filter(a => show === ALL || a.status === show)
    .sort((a, b) => STATUSES.indexOf(a.status) - STATUSES.indexOf(b.status) || b.modified.localeCompare(a.modified));

  return (
    <>
      <div className={styles.heading}>
        <h2>Articles</h2>
        <div className={styles.actions}>
          <Dropdown ariaLabel="Show" options={[ALL].concat(STATUSES).map(name => ({ key: name, text: name }))} selectedKey={show} dropdownWidth="auto" styles={{ root: { width: 190 } }}
            onRenderCaretDown={renderCaret} onChange={(_, option) => option && setShow(option.text)} />
          <PrimaryButton text="Write an article" onClick={onNew} />
        </div>
      </div>
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      {!shown.length && <p className={styles.muted}>{articles.length ? 'Nothing matches.' : 'No articles yet. Write the first one.'}</p>}
      {shown.length > 0 && (
        <div className={styles.scroll}>
          <table className={styles.table}>
            <thead><tr><th>Article</th><th>Topic</th><th>Status</th><th>Changed</th><th>Did it help?</th><th><span className={styles.muted} aria-hidden="true" /></th></tr></thead>
            <tbody>
              {shown.map(article => {
                const count = votes[article.id];
                return (
                  <tr key={article.id}>
                    <td><a href={article.url} data-interception="off">{article.title}</a>{reason(article) && <span className={styles.small}>Needs changes: {reason(article)}</span>}</td>
                    <td>{article.topic || <span className={styles.muted}>No topic</span>}</td>
                    <td>{article.status}{article.published && article.status !== 'Published' && <span className={styles.small}>The last version is still published</span>}</td>
                    <td className={styles.day}><span>{formatDay(article.modified)}</span><span className={styles.small}>{article.editor}</span></td>
                    <td>{count ? `${count.yes} of ${count.yes + count.no} said yes` : <span className={styles.muted}>No answers yet</span>}</td>
                    <td>
                      <div className={styles.actions}>
                        <a data-interception="off" href={`${article.pageUrl}?Mode=Edit`} aria-label={`Edit ${article.title}`}>Edit</a>
                        {(article.status === 'Draft' || article.status === 'Sent back') && (
                          <button type="button" className={styles.linkButton} disabled={!!busy} onClick={() => { publish(article).catch(() => undefined); }}>
                            {busy === article.id ? 'Sending…' : area.needsApproval ? 'Send for approval' : 'Publish'}
                          </button>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </>
  );
};
