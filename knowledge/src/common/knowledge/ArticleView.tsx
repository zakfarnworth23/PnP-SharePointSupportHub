import * as React from 'react';
import { MessageBar } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import styles from './Knowledge.module.scss';
import { Icon } from '../components/Icons';
import type { IArea, IArticle } from '../services/IKnowledgeService';
import type { IHubSettings } from '../services/ISupportHubService';
import type { IKnowledgeAdminService } from '../services/KnowledgeAdminService';
import { readContent } from '../services/articleContent';
import { ArticleStatusBox, DidItHelp, relatedTo } from './ArticleActions';
import { formatDay } from './shared';

export interface IArticleViewProps {
  service: IKnowledgeAdminService;
  area: IArea;
  article: IArticle;
  /** Every article in the area. */
  articles: IArticle[];
  settings: IHubSettings;
  onHome: () => void;
  onTopic: () => void;
  onChanged: (message: string) => Promise<void>;
}

/** An article, written as a SharePoint page and shown in the portal's own design. */
export const ArticleView: React.FC<IArticleViewProps> = ({ service, area, article, articles, settings, onHome, onTopic, onChanged }) => {
  const [content, setContent] = React.useState<ReturnType<typeof readContent>>();
  const [failed, setFailed] = React.useState(false);
  const body = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => {
    let current: boolean = true;
    service.getContent(area, article).then(canvas => {
      const read = readContent(canvas, area.siteUrl);
      if (current) { setContent(read); setFailed(false); }
    }).catch(() => { if (current) { setFailed(true); } });
    return () => { current = false; };
  }, [service, area.key, article.id, article.version, article.modified]);

  const related: IArticle[] = relatedTo(article, articles);
  const goTo = (id: string): void => {
    const heading: HTMLElement | null | undefined = body.current?.querySelector<HTMLElement>(`#${id}`);
    heading?.setAttribute('tabindex', '-1');
    heading?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    heading?.focus({ preventScroll: true });
  };
  const inSharePoint = (text: string): React.ReactElement => (
    <a href={`${article.pageUrl}?full=1`} target="_blank" rel="noopener noreferrer" data-interception="off">{text} <Icon name="external" size={14} /></a>
  );

  return (
    <div className={styles.article}>
      <article>
        <div className={styles.crumbs}>
          <button type="button" className={styles.linkButton} onClick={onHome}>{area.name}</button>
          {article.topic && <><span aria-hidden="true">/</span><button type="button" className={styles.linkButton} onClick={onTopic}>{article.topic}</button></>}
        </div>
        <h1>{article.title}</h1>
        <p className={styles.byline}>
          Updated {formatDay(article.modified)}{article.editor && ` by ${article.editor}`}
          {area.canWrite && <a href={`${article.pageUrl}?Mode=Edit`} data-interception="off">Edit</a>}
        </p>
        <ArticleStatusBox service={service} area={area} article={article} onChanged={onChanged} />
        <div ref={body} className={styles.articleBody}>
          {!content && !failed && <Spinner label="Loading…" />}
          {failed && <MessageBar>This article couldn’t be shown here. {inSharePoint('Open it in SharePoint')}</MessageBar>}
          {!failed && content?.blocks.map((block, index) => {
            switch (block.kind) {
              case 'text':
                // Cleaned by readContent.
                return <div key={index} dangerouslySetInnerHTML={{ __html: block.html }} />;
              case 'picture':
                return <figure key={index}><img src={block.url} alt={block.alt} loading="lazy" />{block.caption && <figcaption>{block.caption}</figcaption>}</figure>;
              case 'line':
                return <hr key={index} />;
              default:
                return <p key={index} className={styles.elsewhere}><strong>{block.name}</strong>{inSharePoint('Open this part in SharePoint')}</p>;
            }
          })}
        </div>
        {article.published && <div className={styles.helped}><DidItHelp key={article.id} service={service} area={area} article={article} settings={settings} /></div>}
      </article>
      {((content?.headings.length || 0) > 1 || related.length > 0) && (
        <aside>
          {(content?.headings.length || 0) > 1 && (
            <section>
              <h2>On this page</h2>
              <ul>{content!.headings.map(h => <li key={h.id}><button type="button" className={styles.linkButton} onClick={() => goTo(h.id)}>{h.text}</button></li>)}</ul>
            </section>
          )}
          {related.length > 0 && (
            <section>
              <h2>Related articles</h2>
              <ul>{related.map(a => <li key={a.id}><a href={a.url} data-interception="off">{a.title}</a></li>)}</ul>
            </section>
          )}
        </aside>
      )}
    </div>
  );
};
