import type { TeamKey } from './ISupportHubService';

/** Part of the Knowledge Base with its own SharePoint site, such as IT. SharePoint decides who can read and write there. */
export interface IArea {
  /** The end of its site's address. */
  key: string;
  /** Its row in the Knowledge Areas list. */
  rowId: number;
  name: string;
  /** What its groups are called. This stays the same if the area is renamed. */
  setUpAs: string;
  siteUrl: string;
  /** Only chosen people can read it, so its articles must not be sent to anyone else. */
  internal: boolean;
  /** The Support Hub team that helps with it, or empty. */
  team: TeamKey | '';
  /** Where to get help without the Support Hub: an email address or a web page. */
  contact: string;
  welcome: string;
  /** Under the welcome. */
  intro: string;
  /** A colour such as #0f6cbd, or empty for the usual one. */
  colour: string;
  emailApprovers: boolean;
  canWrite: boolean;
  canApprove: boolean;
  canManage: boolean;
  needsApproval: boolean;
}

export type ArticleStatus = 'Published' | 'Draft' | 'Waiting for approval' | 'Sent back';

export interface IArticle {
  /** Its number in the site's Site Pages library. */
  id: number;
  area: string;
  title: string;
  /** Short enough for a list. */
  summary: string;
  /** All of its description, for searching. */
  description: string;
  /** Other words people might search for. */
  keywords: string;
  topicId: number;
  topic: string;
  featured: boolean;
  /** Where to read it, in the portal. */
  url: string;
  /** The SharePoint page it's written in. */
  pageUrl: string;
  /** That page's address without the site, for changing it. */
  path: string;
  created: string;
  modified: string;
  editor: string;
  editorId: number;
  version: string;
  /** Of the newest version. Readers only ever get published ones from SharePoint. */
  status: ArticleStatus;
  /** Whether readers can see it. A published article can also have a newer draft. */
  published: boolean;
}

export interface ITopic {
  id: number;
  name: string;
  description: string;
}

/** What the Helpdesk keeps with a request. */
export interface IArticleLink {
  title: string;
  url: string;
}

/** How many people said that an article did and didn't help. */
export interface IHelped {
  yes: number;
  no: number;
}

export interface IKnowledgeService {
  /** The areas that this user can open. */
  getAreas(): Promise<IArea[]>;
  /** The articles in an area, not including templates. */
  getArticles(area: IArea, useCache?: boolean): Promise<IArticle[]>;
  getTopics(area: IArea): Promise<ITopic[]>;
  /** What SharePoint keeps for the page. */
  getContent(area: IArea, article: IArticle): Promise<{ title: string; canvas: string }>;
  /** Addresses of the articles that are read the most, if SharePoint knows. */
  getMostRead(area: IArea): Promise<string[]>;
  /** By the article's number. It's brought up to date when someone who writes articles opens the Knowledge Base. */
  getHelped(area: IArea): Promise<Record<number, IHelped>>;
  /** The portal, optionally at an area, a topic or a new article. */
  getPortalUrl(values?: Record<string, string>): string;
}

/** Asks the side panel, if it's on the page, to open at a team's form, at a request, or at its home page. It sets handled on the event's detail. */
export const OPEN_PANEL_EVENT: string = 'support-hub-open';
export interface IOpenPanel {
  team?: TeamKey;
  /** From requestKey. */
  request?: string;
  home?: boolean;
  handled?: boolean;
}

export function openPanel(target: Omit<IOpenPanel, 'handled'>): boolean {
  const detail: IOpenPanel = { ...target };
  window.dispatchEvent(new CustomEvent(OPEN_PANEL_EVENT, { detail }));
  return !!detail.handled;
}

const COMMON_WORDS: string[] = ('a about after all am an and any are as at be been but by can cant could did do does doesnt dont for from get getting got had has have having '
  + 'help how i if im in into is isnt it its just keep keeps me my need no not of off on or our out please problem so some that the their them then there this to up use '
  + 'using want was we what when where which who why will with wont work working works would you your').split(' ');

const plain = (text: string): string => text.toLowerCase().replace(/[-‐-―'’]/g, '');
const wordsIn = (text: string): string[] => plain(text).split(/[^a-z0-9\u00c0-\uffff]+/).filter(Boolean);
/** So that printing finds printer, and passwords finds password. */
const stem = (word: string): string => {
  const short: string = word.replace(/(ings?|ers?|ed|es|s)$/, '');
  return short.length >= 3 ? short : word;
};

/** The words that say what someone is looking for. If they only typed common ones, those are used. */
export function searchWords(text: string): string[] {
  const all: string[] = wordsIn(text).filter((word, index, list) => list.indexOf(word) === index);
  const useful: string[] = all.filter(word => word.length > 1 && COMMON_WORDS.indexOf(word) === -1);
  return useful.length ? useful : all;
}

/**
 * Finds articles by title, search words, summary and topic, best first. This doesn't wait for SharePoint's search, which can
 * take a while to notice a new article. Suggestions are stricter, because nobody asked for them.
 */
export function findArticles(articles: IArticle[], text: string, suggest: boolean = false): IArticle[] {
  const wanted: string[] = searchWords(text);
  if (!wanted.length || (suggest && !wanted.some(word => word.length > 2 && COMMON_WORDS.indexOf(word) === -1))) {
    return [];
  }
  return articles.map(article => {
    const fields: { words: string[]; worth: number }[] = [
      { words: wordsIn(article.title), worth: 5 }, { words: wordsIn(article.keywords), worth: 4 },
      { words: wordsIn(article.topic), worth: 2 }, { words: wordsIn(article.description), worth: 2 }
    ];
    let score: number = 0;
    let found: number = 0;
    wanted.forEach(word => {
      const best: number = fields.reduce((most, field) => {
        const hit: number = field.words.reduce((value, other) =>
          Math.max(value, other === word ? 1 : stem(other) === stem(word) ? 0.9 : other.indexOf(word) === 0 && word.length > 1 ? 0.8 : 0), 0);
        return Math.max(most, hit * field.worth);
      }, 0);
      score += best;
      found += best > 0 ? 1 : 0;
    });
    return { article, found, score: score * (found / wanted.length) };
  })
    .filter(({ found, score }) => found > 0 && (suggest ? score >= 1.5 : found / wanted.length >= 0.5))
    .sort((a, b) => b.score - a.score || a.article.title.localeCompare(b.article.title))
    .map(({ article }) => article);
}

const SHORT: number = 110;
/**
 * The start of a description. If nobody writes one, SharePoint uses the beginning of the article, with its headings run into
 * the text, so only the first sentence is worth showing.
 */
export function shorten(description: string): string {
  const text: string = description.replace(/\s+/g, ' ').trim();
  const sentence: string = /^.{15,}?[.!?](?=\s|$)/.exec(text)?.[0] || text;
  return sentence.length <= SHORT ? sentence : `${sentence.substring(0, SHORT).replace(/\s+\S*$/, '').replace(/[,;:.]+$/, '')}…`;
}

/** How an article is put into a message. LinkText and the emails turn it into a link. */
export const articleText = (article: IArticleLink): string => `${article.title}: ${article.url}`;

export function readArticles(value: unknown): IArticleLink[] {
  try {
    const links: IArticleLink[] = JSON.parse(String(value || '[]'));
    return links.filter(link => typeof link.title === 'string' && /^https:\/\//.test(link.url)).map(({ title, url }) => ({ title, url }));
  } catch {
    return [];
  }
}

/** Whether two addresses are the same page. SharePoint's search writes them slightly differently. */
export function samePage(a: string, b: string): boolean {
  const tidy = (url: string): string => {
    try { return decodeURIComponent(url).toLowerCase(); } catch { return url.toLowerCase(); }
  };
  return tidy(a) === tidy(b);
}
