import * as React from 'react';
import styles from './Knowledge.module.scss';
import { Icon } from '../components/Icons';
import { findArticles, type IArticle } from '../services/IKnowledgeService';

const MOST: number = 5;

export interface ISearchBoxProps {
  articles: IArticle[];
  value: string;
  onChange: (text: string) => void;
  /** Shows all the results. */
  onSearch: (text: string) => void;
}

/** Suggests articles as someone types. */
export const SearchBox: React.FC<ISearchBoxProps> = ({ articles, value, onChange, onSearch }) => {
  const id: string = React.useId();
  const [open, setOpen] = React.useState(false);
  const [active, setActive] = React.useState(-1);
  const found: IArticle[] = React.useMemo(() => value.trim().length > 1 ? findArticles(articles, value) : [], [articles, value]);
  const shown: IArticle[] = found.slice(0, MOST);
  const showing: boolean = open && value.trim().length > 1;
  // The last row shows all the results.
  const rows: number = shown.length + 1;

  const choose = (index: number): void => {
    setOpen(false);
    if (index >= 0 && index < shown.length) {
      window.location.href = shown[index].url;
    } else if (value.trim()) {
      onSearch(value.trim());
    }
  };
  const onKeyDown = (event: React.KeyboardEvent): void => {
    if (event.key === 'Enter') {
      choose(active);
    } else if (event.key === 'Escape') {
      setOpen(false);
    } else if (showing && (event.key === 'ArrowDown' || event.key === 'ArrowUp')) {
      setActive((active + (event.key === 'ArrowDown' ? 1 : active < 0 ? 0 : -1) + rows) % rows);
    } else {
      return;
    }
    event.preventDefault();
  };

  return (
    <div className={styles.find}>
      <label className={styles.findBox}>
        <Icon name="search" />
        <input type="text" role="combobox" aria-label="Search for help" placeholder="Search for help" autoComplete="off" maxLength={200} value={value}
          aria-expanded={showing} aria-controls={id} aria-autocomplete="list" aria-activedescendant={showing && active >= 0 ? `${id}-${active}` : undefined}
          onFocus={() => setOpen(true)} onBlur={() => window.setTimeout(() => setOpen(false), 150)} onKeyDown={onKeyDown}
          onChange={event => { onChange(event.target.value); setActive(-1); setOpen(true); }} />
      </label>
      {showing && (
        <ul id={id} role="listbox" aria-label="Suggestions" className={styles.suggestions}>
          {shown.map((article, index) => (
            <li key={article.id} id={`${id}-${index}`} role="option" aria-selected={index === active} onMouseEnter={() => setActive(index)}
              onMouseDown={event => { event.preventDefault(); choose(index); }}>
              {article.title}
              <span className={styles.small}>{[article.topic, article.summary].filter(Boolean).join('. ')}</span>
            </li>
          ))}
          <li id={`${id}-${shown.length}`} role="option" aria-selected={active === shown.length} onMouseEnter={() => setActive(shown.length)}
            onMouseDown={event => { event.preventDefault(); choose(shown.length); }}>
            {found.length > MOST ? `See all ${found.length} results` : found.length ? 'Search inside articles too' : 'No titles match. Search inside articles'}
          </li>
        </ul>
      )}
    </div>
  );
};
