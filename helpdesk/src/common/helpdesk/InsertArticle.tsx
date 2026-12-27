import * as React from 'react';
import styles from './Helpdesk.module.scss';
import { Icon } from '../components/Icons';
import { useArticles } from '../components/useArticles';
import { findArticles, type IArea, type IArticle, type IKnowledgeService } from '../services/IKnowledgeService';
import type { ISupportHubService, TeamKey } from '../services/ISupportHubService';

const MOST: number = 6;

export interface IInsertArticleProps {
  service: ISupportHubService;
  knowledge: IKnowledgeService;
  team: TeamKey;
  subject: string;
  /** For notes, which only staff see. Internal articles are never offered for a reply. */
  includeInternal: boolean;
  disabled: boolean;
  onChoose: (article: IArticle) => void;
}

/** Finds an article to put into a reply or a note, starting with ones that match the request. */
export const InsertArticle: React.FC<IInsertArticleProps> = ({ service, knowledge, team, subject, includeInternal, disabled, onChoose }) => {
  const [open, setOpen] = React.useState(false);
  const [text, setText] = React.useState('');
  const button = React.useRef<HTMLButtonElement>(null);
  const box = React.useRef<HTMLDivElement>(null);
  const found = useArticles(service, open);
  const close = (): void => { setOpen(false); setText(''); button.current?.focus(); };

  const areas: IArea[] = (found?.areas || []).filter(area => includeInternal || !area.internal);
  const keys: string[] = areas.map(area => area.key);
  const articles: IArticle[] = (found?.articles || []).filter(article => keys.indexOf(article.area) !== -1);
  const searching: boolean = text.trim().length > 1;
  const shown: IArticle[] = (searching ? findArticles(articles, text) : findArticles(articles, subject, true)).slice(0, MOST);
  const areaName = (article: IArticle): string => areas.filter(area => area.key === article.area)[0].name;
  // The team's own area comes first, and one everybody can read before an internal one.
  const writable: IArea | undefined = (found?.areas || []).filter(area => area.canWrite)
    .sort((a, b) => Number(b.team === team) - Number(a.team === team) || Number(a.internal) - Number(b.internal))[0];

  return (
    <div className={styles.insertArticle} onKeyDown={event => { if (open && event.key === 'Escape') { event.stopPropagation(); close(); } }}
      onBlur={event => { if (event.relatedTarget && !box.current?.contains(event.relatedTarget)) { setOpen(false); } }} ref={box}>
      <button ref={button} type="button" className={styles.linkButton} disabled={disabled} aria-expanded={open} aria-haspopup="dialog" onClick={() => setOpen(!open)}>Insert article</button>
      {open && (
        <div className={styles.articlePicker} role="dialog" aria-label="Insert an article">
          <label className={styles.search}>
            <Icon name="search" size={16} />
            <input type="search" autoFocus placeholder="Search articles" aria-label="Search articles" value={text} onChange={event => setText(event.target.value)} />
          </label>
          {!found && <p className={styles.muted}>Loading…</p>}
          {found && !shown.length && <p className={styles.muted}>{searching ? 'Nothing found.' : 'Nothing matches this request. Search for an article above.'}</p>}
          {shown.length > 0 && (
            <ul aria-label={searching ? 'Results' : 'Suggested'}>
              {shown.map(article => (
                <li key={`${article.area}-${article.id}`}>
                  <button type="button" onClick={() => { onChoose(article); close(); }}>
                    {article.title}<span>{searching ? '' : 'Suggested. '}{[areaName(article), article.topic].filter(Boolean).join(', ')}</span>
                  </button>
                </li>
              ))}
            </ul>
          )}
          {writable && (
            <a href={knowledge.getPortalUrl({ area: writable.key, view: 'articles', new: '1', title: subject })} target="_blank" rel="noopener noreferrer">Write a new article from this request</a>
          )}
        </div>
      )}
    </div>
  );
};
