import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import { isColour } from '../theme';
import { shorten, type ArticleStatus, type IArea, type IArticle, type IKnowledgeService, type ITopic } from './IKnowledgeService';
import type { IServiceContext } from './SupportHubService';

export const DEFAULT_PORTAL_URL: string = '/sites/KnowledgeBase';
const PORTAL_PAGE: string = 'SitePages/Help.aspx';
const AREAS_PATH: string = 'Lists/KnowledgeAreas';
const TOPICS_PATH: string = 'Lists/KnowledgeTopics';
const PAGES_PATH: string = 'SitePages';
const CACHE_MS: number = 5 * 60 * 1000;

const CAN_ADD: number = 0x2;
const CAN_EDIT: number = 0x4;
const CAN_APPROVE: number = 0x10;
const CAN_MANAGE: number = 0x2000000;

export interface IAreaRow {
  Id: number;
  Title?: string;
  SiteUrl?: string;
  SetUpAs?: string;
  Audience?: string;
  Team?: string;
  Contact?: string;
  Welcome?: string;
  Intro?: string;
  Colour?: string;
  EmailApprovers?: string;
  InUse?: string;
  SortOrder?: number;
}

interface IPageItem {
  Id: number;
  Title?: string;
  Description?: string;
  FileRef: string;
  FileLeafRef: string;
  Created: string;
  Modified: string;
  EditorId: number;
  Editor?: { Title?: string };
  KbKeywords?: string;
  KbFeatured?: boolean;
  KbTopicId?: number;
  KbTopic?: { Title?: string };
  OData__UIVersionString?: string;
  OData__ModerationStatus?: number;
}

export const isTemplate = (item: { FileRef: string }): boolean => /\/SitePages\/Templates\//i.test(item.FileRef);

/** SharePoint's numbers for approval, or without approval, whether it is a whole version. */
export function readStatus(version: string, moderation: number | undefined): ArticleStatus {
  if (moderation === undefined) {
    return /\.0$/.test(version) ? 'Published' : 'Draft';
  }
  return (['Published', 'Sent back', 'Waiting for approval'] as ArticleStatus[])[moderation] || 'Draft';
}

/** Reads the Knowledge Base for all three apps. */
export class KnowledgeService implements IKnowledgeService {
  protected readonly _portalUrl: string;
  private _areas: { at: number; loading: Promise<IArea[]> } | undefined;
  private readonly _articles: Record<string, { at: number; loading: Promise<IArticle[]> }> = {};

  public constructor(protected readonly _context: IServiceContext, portalUrl?: string) {
    this._portalUrl = new URL(portalUrl || DEFAULT_PORTAL_URL, _context.pageContext.web.absoluteUrl).href.replace(/\/SitePages\/.*$/i, '').replace(/\/+$/, '');
  }

  public getPortalUrl(values: Record<string, string> = {}): string {
    const query: string = Object.keys(values).filter(name => values[name]).map(name => `${name}=${encodeURIComponent(values[name])}`).join('&');
    return `${this._portalUrl}/${PORTAL_PAGE}${query && `?${query}`}`;
  }

  public getAreas(): Promise<IArea[]> {
    if (!this._areas || Date.now() - this._areas.at > CACHE_MS) {
      const loading: Promise<IArea[]> = this._loadAreas();
      this._areas = { at: Date.now(), loading };
      loading.catch(() => { this._areas = undefined; });
    }
    return this._areas.loading;
  }

  public getArticles(area: IArea, useCache: boolean = true): Promise<IArticle[]> {
    const known = this._articles[area.key];
    if (!useCache || !known || Date.now() - known.at > CACHE_MS) {
      const loading: Promise<IArticle[]> = this._loadArticles(area);
      this._articles[area.key] = { at: Date.now(), loading };
      loading.catch(() => { delete this._articles[area.key]; });
    }
    return this._articles[area.key].loading;
  }

  public async getTopics(area: IArea): Promise<ITopic[]> {
    const data = await this._get<{ value: { Id: number; Title?: string; About?: string; SortOrder?: number }[] }>(
      `${this._list(area.siteUrl, TOPICS_PATH)}/items?$select=Id,Title,About,SortOrder&$top=200`
    );
    return data.value.filter(row => row.Title).sort((a, b) => (a.SortOrder ?? 999) - (b.SortOrder ?? 999) || a.Id - b.Id)
      .map(row => ({ id: row.Id, name: row.Title!, description: row.About || '' }));
  }

  protected _forgetAreas(): void {
    this._areas = undefined;
  }

  private async _loadAreas(): Promise<IArea[]> {
    const { value } = await this._get<{ value: IAreaRow[] }>(`${this._list(this._portalUrl, AREAS_PATH)}/items`
      + '?$select=Id,Title,SiteUrl,SetUpAs,Audience,Team,Contact,Welcome,Intro,Colour,EmailApprovers,InUse,SortOrder&$top=100');
    const rows: IAreaRow[] = value.filter(row => row.Title && row.SetUpAs && row.SiteUrl && !/^no$/i.test(row.InUse || ''))
      .sort((a, b) => (a.SortOrder ?? 999) - (b.SortOrder ?? 999) || a.Id - b.Id);
    const areas: (IArea | undefined)[] = await Promise.all(rows.map(row => this._readArea(row)));
    return areas.filter((area): area is IArea => !!area);
  }

  /** Nothing if this user can't open it. */
  private async _readArea(row: IAreaRow): Promise<IArea | undefined> {
    // Only sites in this tenant.
    const site: URL = new URL(row.SiteUrl!, this._portalUrl);
    if (site.origin !== new URL(this._portalUrl).origin) {
      return undefined;
    }
    const siteUrl: string = site.href.replace(/\/+$/, '');
    const response: SPHttpClientResponse = await this._context.spHttpClient.get(
      `${this._list(siteUrl, PAGES_PATH)}?$select=EffectiveBasePermissions,EnableModeration`, SPHttpClient.configurations.v1
    );
    if (response.status === 403 || response.status === 404) {
      return undefined;
    }
    const pages = await this._read<{ EffectiveBasePermissions: { Low: string }; EnableModeration?: boolean }>(response);
    const low: number = Number(pages.EffectiveBasePermissions.Low);
    const can = (permission: number): boolean => (low & permission) === permission;
    return {
      key: siteUrl.split('/').pop()!,
      rowId: row.Id,
      name: row.Title!,
      setUpAs: row.SetUpAs!,
      siteUrl,
      // Anything other than Everyone is treated as private, in case it was mistyped.
      internal: !/^everyone$/i.test((row.Audience || '').trim()),
      team: row.Team === 'IT Support' ? 'it' : row.Team === 'Site Team' ? 'siteTeam' : '',
      contact: (row.Contact || '').trim(),
      welcome: row.Welcome?.trim() || 'How can we help you, {first name}?',
      intro: row.Intro?.trim() || '',
      colour: isColour(row.Colour?.trim()) ? row.Colour!.trim() : '',
      emailApprovers: !/^no$/i.test(row.EmailApprovers || ''),
      canWrite: can(CAN_ADD | CAN_EDIT),
      canApprove: can(CAN_APPROVE),
      canManage: can(CAN_MANAGE),
      needsApproval: !!pages.EnableModeration
    };
  }

  private async _loadArticles(area: IArea): Promise<IArticle[]> {
    return (await this._loadPages(area)).filter(item => !isTemplate(item) && !/^(home|help)\.aspx$/i.test(item.FileLeafRef)).map(item => {
      const version: string = item.OData__UIVersionString || '1.0';
      return {
        id: item.Id,
        area: area.key,
        title: item.Title || item.FileLeafRef.replace(/\.aspx$/i, ''),
        summary: shorten(item.Description || ''),
        description: item.Description || '',
        keywords: item.KbKeywords || '',
        topicId: item.KbTopicId || 0,
        topic: item.KbTopic?.Title || '',
        featured: !!item.KbFeatured,
        url: this.getPortalUrl({ area: area.key, article: String(item.Id) }),
        pageUrl: new URL(area.siteUrl).origin + item.FileRef.split('/').map(encodeURIComponent).join('/'),
        path: item.FileRef,
        created: item.Created,
        modified: item.Modified,
        editor: item.Editor?.Title || '',
        editorId: item.EditorId,
        version,
        // Readers are only ever given what's published.
        status: area.canWrite || area.canApprove ? readStatus(version, area.needsApproval ? item.OData__ModerationStatus : undefined) : 'Published',
        published: !area.canWrite && !area.canApprove ? true : Number(version.split('.')[0]) > 0
      };
    });
  }

  /** Every page in the area's library, including templates. */
  protected async _loadPages(area: IArea): Promise<IPageItem[]> {
    const status: string = area.needsApproval && (area.canWrite || area.canApprove) ? ',OData__ModerationStatus' : '';
    let next: string = `${this._list(area.siteUrl, PAGES_PATH)}/items?$select=Id,Title,Description,FileRef,FileLeafRef,Created,Modified,EditorId,Editor/Title,`
      + `KbKeywords,KbFeatured,KbTopicId,KbTopic/Title,OData__UIVersionString${status}&$expand=Editor,KbTopic&$filter=FSObjType eq 0&$top=500`;
    const items: IPageItem[] = [];
    while (next) {
      const data = await this._get<{ value: IPageItem[]; '@odata.nextLink'?: string; 'odata.nextLink'?: string }>(next);
      items.push(...data.value);
      next = data['@odata.nextLink'] || data['odata.nextLink'] || '';
    }
    return items;
  }

  /** By address, which stays the same if someone renames the list. */
  protected _list(siteUrl: string, path: string): string {
    return `${siteUrl}/_api/web/GetList('${encodeURI(`${new URL(siteUrl).pathname.replace(/\/$/, '')}/${path}`)}')`;
  }

  protected async _get<T>(url: string): Promise<T> {
    return this._read<T>(await this._context.spHttpClient.get(url, SPHttpClient.configurations.v1));
  }

  protected async _post<T = void>(url: string, body?: unknown, headers?: Record<string, string>): Promise<T> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      ...(headers && { headers }), ...(body !== undefined && { body: JSON.stringify(body) })
    });
    return this._read<T>(response);
  }

  protected async _read<T>(response: SPHttpClientResponse): Promise<T> {
    const text: string = await response.text();
    let data: { 'odata.error'?: { message?: { value?: string } }; error?: { message?: string | { value?: string } } } | undefined;
    try { data = text ? JSON.parse(text) : undefined; } catch { data = undefined; }
    if (!response.ok) {
      const message = data?.['odata.error']?.message || data?.error?.message;
      const reason: string = (typeof message === 'string' ? message : message?.value) || '';
      throw new Error(`SharePoint returned ${response.status} ${response.statusText}${reason && `: ${reason}`}`);
    }
    return data as T;
  }
}

export { AREAS_PATH, PAGES_PATH, TOPICS_PATH };
