import { requestKey } from './unread';
import { RESOLVED, WAITING, type ITeam, type ITrackedRequest, type TeamKey } from './ISupportHubService';

export type CardKind = 'requests' | 'status' | 'article' | 'popular' | 'it' | 'siteTeam' | 'helpdesk';
export type CardSize = 'small' | 'normal' | 'wide';
/** The one to show on a My requests card, and why. */
export type RequestMoment = 'news' | 'waiting' | 'open' | 'fixed' | 'none';

const FIXED_FOR_MS: number = 7 * 24 * 60 * 60 * 1000;

/** The most important request comes first: something new, then something waiting for them, then progress, then a recent fix. */
export function pickRequest(requests: ITrackedRequest[], unread: string[], now: number = Date.now()): { moment: RequestMoment; request?: ITrackedRequest; otherOpen: number } {
  const newest: ITrackedRequest[] = requests.slice().sort((a, b) => new Date(b.modified).getTime() - new Date(a.modified).getTime());
  const open: ITrackedRequest[] = newest.filter(r => r.status !== RESOLVED);
  const choose = (moment: RequestMoment, request: ITrackedRequest): { moment: RequestMoment; request: ITrackedRequest; otherOpen: number } =>
    ({ moment, request, otherOpen: open.filter(r => r !== request).length });
  const news: ITrackedRequest | undefined = newest.filter(r => unread.indexOf(requestKey(r)) !== -1)[0];
  if (news) {
    return choose('news', news);
  }
  const waiting: ITrackedRequest | undefined = open.filter(r => r.status === WAITING)[0];
  if (waiting) {
    return choose('waiting', waiting);
  }
  if (open.length) {
    return choose('open', open[0]);
  }
  // Not one they closed themselves, because that isn't news to them.
  const fixed: ITrackedRequest | undefined = newest.filter(r => r.status === RESOLVED && !r.lastChangedByMe && now - new Date(r.modified).getTime() < FIXED_FOR_MS)[0];
  return fixed ? choose('fixed', fixed) : { moment: 'none', otherOpen: 0 };
}

export function shortText(text: string, most: number): string {
  const plain: string = text.replace(/\s+/g, ' ').trim();
  return plain.length <= most ? plain : `${plain.substring(0, most).replace(/\s+\S*$/, '')}…`;
}

/** For example: 25 minutes ago, or yesterday. */
export function ago(value: string, now: number = Date.now()): string {
  const minutes: number = Math.max(0, Math.round((now - new Date(value).getTime()) / 60000));
  const some = (count: number, unit: string): string => `${count} ${unit}${count === 1 ? '' : 's'} ago`;
  if (minutes < 60) {
    return minutes < 2 ? 'just now' : some(minutes, 'minute');
  }
  const midnight = (at: number): number => new Date(at).setHours(0, 0, 0, 0);
  const days: number = Math.round((midnight(now) - midnight(new Date(value).getTime())) / 86400000);
  return days === 0 ? some(Math.round(minutes / 60), 'hour') : days === 1 ? 'yesterday' : some(days, 'day');
}

/** At the start of a sentence, such as: The Site Team is working on it. */
export const teamAtStart = (teams: Record<TeamKey, ITeam>, team: TeamKey): string => {
  const { sentenceName } = teams[team];
  return sentenceName.charAt(0).toUpperCase() + sentenceName.substring(1);
};

const PICTURE: string = 'd1d91016-032f-456d-98a4-721247c305e8';
const TITLE_AREA: string = 'cbe7b0a9-3504-44dd-a3a3-0e5cacd07788';

/** The first picture in an article, wherever it is on the page. Nothing in the article is run or shown. */
export function firstPicture(canvas: string, site: string): string {
  interface IControl {
    controlType?: number;
    innerHTML?: string;
    webPartId?: string;
    position?: { zoneIndex?: number; sectionIndex?: number; controlIndex?: number };
    webPartData?: { serverProcessedContent?: { imageSources?: Record<string, string> } };
  }
  const safe = (value: string | undefined): string => {
    try {
      const url: URL = new URL(value || '', site);
      return value && url.protocol === 'https:' ? url.href : '';
    } catch {
      return '';
    }
  };
  let controls: IControl[];
  try { controls = JSON.parse(canvas || '[]'); } catch { return ''; }
  const at = ({ position = {} }: IControl): number => (position.zoneIndex || 0) * 10000 + (position.sectionIndex || 0) * 100 + (position.controlIndex || 0);
  return controls.slice().sort((a, b) => at(a) - at(b)).map(control => {
    if (control.controlType === 4) {
      const picture: Element | null = new DOMParser().parseFromString(control.innerHTML || '', 'text/html').querySelector('[data-imageurl], img[src]');
      return safe(picture?.getAttribute('data-imageurl') || picture?.getAttribute('src') || '');
    }
    const id: string = (control.webPartId || '').toLowerCase();
    return id === PICTURE || id === TITLE_AREA ? safe(control.webPartData?.serverProcessedContent?.imageSources?.imageSource) : '';
  }).filter(Boolean)[0] || '';
}

/** Only worth saying if enough people have answered and most of them said yes. */
export function describeHelped(votes: { yes: number; no: number } | undefined): string {
  const all: number = votes ? votes.yes + votes.no : 0;
  return votes && all >= 5 && votes.yes / all >= 0.6 ? `${votes.yes} of ${all} people said this helped` : '';
}
