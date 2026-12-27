import * as React from 'react';
import { MessageBar } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import styles from './Knowledge.module.scss';
import { Icon } from '../components/Icons';
import { usePolling } from '../components/usePolling';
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
  /** Beside SharePoint's editor: shows what readers will see, and keeps up with the draft as it is saved. */
  preview: boolean;
  onHome: () => void;
  onTopic: () => void;
  onChanged: (message: string) => Promise<void>;
}

const PREVIEW_MS: number = 3000;

/** An article, written as a SharePoint page and shown in the portal's own design. */
export const ArticleView: React.FC<IArticleViewProps> = ({ service, area, article, articles, settings, preview, onHome, onTopic, onChanged }) => {
  const [content, setContent] = React.useState<ReturnType<typeof readContent>>();
  const [failed, setFailed] = React.useState(false);
  const [title, setTitle] = React.useState('');
  const [updated, setUpdated] = React.useState<Date>();
  const last = React.useRef('');
  const body = React.useRef<HTMLDivElement>(null);
  const show = (page: { title: string; canvas: string }): void => {
    const read = readContent(page.canvas, area.siteUrl);
    last.current = `${page.title}\n${page.canvas}`;
    setContent(read);
    setTitle(page.title);
    setUpdated(new Date());
    setFailed(false);
  };
  // Only when something has changed, so that the page stays still while someone reads it.
  usePolling(async () => {
    const page = await service.getContent(area, article);
    if (`${page.title}\n${page.canvas}` !== last.current) { show(page); }
  }, PREVIEW_MS, preview, 0);
  React.useEffect(() => {
    let current: boolean = true;
    service.getContent(area, article).then(page => {
      if (current) { show(page); }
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
    <>
    {preview && (
      <div className={styles.previewBar} role="status">
        <strong>Preview</strong> This is what readers will see. It updates when SharePoint saves your draft{updated && `, last at ${updated.toLocaleTimeString(undefined, { hour: '2-digit', minute: '2-digit', second: '2-digit' })}`}.
      </div>
    )}
    <div className={styles.article}>
      <article>
        <div className={styles.crumbs}>
          <button type="button" className={styles.linkButton} onClick={onHome}>{area.name}</button>
          {article.topic && <><span aria-hidden="true">/</span><button type="button" className={styles.linkButton} onClick={onTopic}>{article.topic}</button></>}
        </div>
        <h1>{title || article.title}</h1>
        <p className={styles.byline}>
          Updated {formatDay(article.modified)}{article.editor && ` by ${article.editor}`}
          {area.canWrite && !preview && <a href={`${article.pageUrl}?Mode=Edit`} data-interception="off">Edit</a>}
        </p>
        {!preview && <ArticleStatusBox service={service} area={area} article={article} onChanged={onChanged} />}
        <div ref={body} className={styles.articleBody}>
          {!content && !failed && <Spinner label="Loading…" />}
          {failed && <MessageBar>This article couldn’t be shown here. {inSharePoint('Open it in SharePoint')}</MessageBar>}
          {!failed && content?.blocks.map((block, index) => {
            switch (block.kind) {
              case 'text':
                // Cleaned by readContent.
                return <div key={index} dangerouslySetInnerHTML={{ __html: block.html }} />;
              case 'picture':
                return <figure key={index} style={{ textAlign: block.align }}><img src={block.url} alt={block.alt} width={block.width} loading="lazy" />{block.caption && <figcaption>{block.caption}</figcaption>}</figure>;
              case 'line':
                return <hr key={index} />;
              default:
                return <p key={index} className={styles.elsewhere}><strong>{block.name}</strong>{inSharePoint('Open this part in SharePoint')}</p>;
            }
          })}
        </div>
        {(article.published || preview) && <div className={styles.helped}><DidItHelp key={article.id} service={service} area={area} article={article} settings={settings} preview={preview} /></div>}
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
    </>
  );
};
