import { HelpdeskService } from './HelpdeskService';
import type { IKnowledgeService } from './IKnowledgeService';
import { KnowledgeService } from './KnowledgeService';
import { StatusService } from './StatusService';
import type { IStatusService } from './serviceStatus';
import type { IHelpdeskService } from './HelpdeskService';
import type { IServiceContext } from './SupportHubService';

export interface ICardServices {
  hub: IHelpdeskService;
  status: IStatusService;
  /** The Knowledge Base that Support Hub is connected to, or the usual one. Read the hub's settings first. */
  getKnowledge: () => IKnowledgeService;
}

// Every card on a page uses the same ones, so that seven cards don't each read everything.
const shared: Record<string, ICardServices> = {};

export function getCardServices(context: IServiceContext, siteUrl: string): ICardServices {
  if (!shared[siteUrl]) {
    const hub: HelpdeskService = new HelpdeskService(context, siteUrl);
    let usual: IKnowledgeService | undefined;
    shared[siteUrl] = {
      hub,
      status: new StatusService(context, siteUrl),
      getKnowledge: () => hub.getKnowledge() || (usual = usual || new KnowledgeService(context))
    };
  }
  return shared[siteUrl];
}
