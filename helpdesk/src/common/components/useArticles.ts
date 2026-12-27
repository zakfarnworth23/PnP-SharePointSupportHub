import * as React from 'react';
import type { IArea, IArticle, IKnowledgeService } from '../services/IKnowledgeService';
import type { ISupportHubService } from '../services/ISupportHubService';

export interface IArticles {
  areas: IArea[];
  /** Published ones only, from every area this person can open. */
  articles: IArticle[];
}

/** Articles from the Knowledge Base, if there is one. Nothing is read until it's wanted, because most pages never need them. */
export function useArticles(service: ISupportHubService, wanted: boolean): IArticles | undefined {
  const [found, setFound] = React.useState<IArticles>();
  React.useEffect(() => {
    const knowledge: IKnowledgeService | undefined = service.getKnowledge();
    if (!wanted || !knowledge) {
      return undefined;
    }
    let current: boolean = true;
    const load = async (): Promise<void> => {
      const areas: IArea[] = await knowledge.getAreas();
      // One area with a problem shouldn't hide the rest.
      const lists: IArticle[][] = await Promise.all(areas.map(area => knowledge.getArticles(area).catch(() => [])));
      if (current) {
        setFound({ areas, articles: lists.reduce((all, list) => all.concat(list), []).filter(article => article.published) });
      }
    };
    load().catch(() => { if (current) { setFound({ areas: [], articles: [] }); } });
    return () => { current = false; };
  }, [service, wanted]);
  return found;
}
