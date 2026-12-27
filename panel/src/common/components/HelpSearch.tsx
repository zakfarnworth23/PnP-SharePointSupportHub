import * as React from 'react';
import styles from './SupportHub.module.scss';
import { Icon } from './Icons';
import { useArticles } from './useArticles';
import { findArticles, type IArticle, type IKnowledgeService } from '../services/IKnowledgeService';
import type { ISupportHubService, TeamKey } from '../services/ISupportHubService';

const MOST_RESULTS: number = 6;
const MOST_SUGGESTIONS: number = 3;
const SUGGEST_AFTER_MS: number = 400;

const Results: React.FC<{ articles: IArticle[] }> = ({ articles }) => (
  <ul className={styles.helpResults}>
    {articles.map(article => (
      <li key={`${article.area}-${article.id}`}>
        <a href={article.url} data-interception="off" target="_blank" rel="noopener noreferrer">{article.title}</a>
        {article.summary && <span>{article.summary}</span>}
      </li>
    ))}
  </ul>
);

/** Searches the Knowledge Base from the home page. */
export const HelpSearch: React.FC<{ service: ISupportHubService; knowledge: IKnowledgeService }> = ({ service, knowledge }) => {
  const [text, setText] = React.useState('');
  const [wanted, setWanted] = React.useState(false);
  const found = useArticles(service, wanted);
  const searching: boolean = text.trim().length > 1;
  const matches: IArticle[] = found && searching ? findArticles(found.articles, text) : [];
  const area: string = matches[0]?.area || found?.areas[0]?.key || '';
  return (
    <div className={styles.helpSearch}>
      <label className={styles.helpBox}>
        <Icon name="search" size={18} />
        <input type="search" placeholder="Search for help" aria-label="Search for help" maxLength={200} value={text}
          onFocus={() => setWanted(true)} onChange={event => { setWanted(true); setText(event.target.value); }} />
      </label>
      {searching && found && (
        <div aria-live="polite">
          {matches.length > 0 ? <Results articles={matches.slice(0, MOST_RESULTS)} /> : <p className={styles.fieldHint}>Nothing found. Try different words, or send a request below.</p>}
          <a className={styles.websiteLink} href={knowledge.getPortalUrl({ area, view: 'search', q: text.trim() })} target="_blank" rel="noopener noreferrer">
            Search the Knowledge Base <Icon name="external" size={16} />
          </a>
        </div>
      )}
    </div>
  );
};

/** Articles that might answer a request before it's sent. */
export const Suggestions: React.FC<{ service: ISupportHubService; team: TeamKey; text: string }> = ({ service, team, text }) => {
  const [settled, setSettled] = React.useState('');
  React.useEffect(() => {
    const timer: number = window.setTimeout(() => setSettled(text.trim()), SUGGEST_AFTER_MS);
    return () => window.clearTimeout(timer);
  }, [text]);
  const found = useArticles(service, settled.length > 2);
  const keys: string[] = (found?.areas || []).filter(area => area.team === team).map(area => area.key);
  const matches: IArticle[] = settled.length > 2 ? findArticles((found?.articles || []).filter(article => keys.indexOf(article.area) !== -1), settled, true) : [];
  return (
    <div aria-live="polite">
      {matches.length > 0 && (
        <div className={styles.suggestions}>
          <strong>These might fix it now</strong>
          <Results articles={matches.slice(0, MOST_SUGGESTIONS).map(article => ({ ...article, summary: '' }))} />
        </div>
      )}
    </div>
  );
};
