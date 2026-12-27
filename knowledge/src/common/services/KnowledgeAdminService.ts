import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import { createHubTheme, isColour } from '../theme';
import { buildEmail, LOGO_ID } from './emails';
import { loadLogo } from './logo';
import { searchWords, type IArea, type IArticle, type IKnowledgeService } from './IKnowledgeService';
import { DEFAULT_SETTINGS, type IHubSettings, type IPerson, type ISupportHubService } from './ISupportHubService';
import { AREAS_PATH, isTemplate, KnowledgeService, PAGES_PATH, TOPICS_PATH } from './KnowledgeService';
import { explainMailError, httpsUrl, SupportHubService, type IServiceContext } from './SupportHubService';

const SETTINGS_PATH: string = 'Lists/KnowledgeSettings';
const LOG_PATH: string = 'Lists/ArticleLog';
const FEEDBACK_PATH: string = 'Lists/ArticleFeedback';

export type AreaRole = 'Readers' | 'Writers' | 'Approvers';
export type LogAction = 'Sent' | 'Approved' | 'Sent back';

export interface ILogEntry {
  articleId: number;
  version: string;
  action: LogAction;
  comment: string;
  by: string;
  email: string;
  at: string;
}

export interface INewArticle {
  title: string;
  topicId: number;
  /** The page to copy, or 0 to start empty. */
  templateId: number;
}

export type AreaLook = Pick<IArea, 'name' | 'welcome' | 'intro' | 'colour' | 'contact' | 'emailApprovers'>;

export interface IKnowledgeAdminService extends IKnowledgeService {
  getTemplates(area: IArea): Promise<{ id: number; name: string }[]>;
  /** What SharePoint keeps for the page. Read it with readContent. */
  getContent(area: IArea, article: IArticle): Promise<{ title: string; canvas: string }>;
  /** Makes a draft from a template, and returns the address to edit it at. */
  createArticle(area: IArea, article: INewArticle): Promise<string>;
  /** Publishes it, or sends it for approval if the area needs that. Returns a message if something needs saying. */
  publish(area: IArea, article: IArticle): Promise<string | undefined>;
  /** Emails the approvers about an article that this user sent from SharePoint's own editor, unless that has been done. */
  tellApprovers(area: IArea, article: IArticle): Promise<string | undefined>;
  /** Fails if it has changed since it was read. */
  approve(area: IArea, article: IArticle, comment: string): Promise<string | undefined>;
  sendBack(area: IArea, article: IArticle, comment: string): Promise<string | undefined>;
  /** Newest first. */
  getLog(area: IArea): Promise<ILogEntry[]>;
  getMembers(area: IArea, role: AreaRole): Promise<IPerson[]>;
  addMember(area: IArea, role: AreaRole, person: IPerson): Promise<void>;
  removeMember(area: IArea, role: AreaRole, person: IPerson): Promise<void>;
  setNeedsApproval(area: IArea, on: boolean): Promise<void>;
  /** Whether this user can change what's in the Knowledge Areas list. */
  canChangeLook(): Promise<boolean>;
  saveLook(area: IArea, look: AreaLook): Promise<void>;
  vote(area: IArea, article: IArticle, helped: boolean): Promise<void>;
  /** For each article's number, how many people said yes and no. */
  getVotes(area: IArea): Promise<Record<number, { yes: number; no: number }>>;
  /** Addresses of the articles that are read the most, if SharePoint knows. */
  getMostRead(area: IArea): Promise<string[]>;
  /** Articles with the words anywhere in them, from SharePoint's own search. */
  searchInside(area: IArea, text: string): Promise<string[]>;
  getSharePointUrl(area: IArea, what: 'topics' | 'articles' | 'templates' | 'areas'): string;
  /** Reads the areas again, after one has changed. */
  reload(): void;
}

/** The look comes from the Support Hub if there is one, so there's only one logo and colour to change. */
export class PortalHub extends SupportHubService {
  private readonly _portal: string;
  private _rows: Promise<Record<string, string>> | undefined;

  public constructor(context: IServiceContext, portalUrl: string) {
    super(context, portalUrl);
    this._portal = portalUrl;
  }

  public async getSettings(useCache: boolean = false): Promise<IHubSettings> {
    this._rows = this._rows || this._get<{ value: { Title: string; SettingValue?: string }[] }>(
      `${this._listByPath(this._siteUrl, SETTINGS_PATH)}/items?$select=Title,SettingValue&$top=100`
    ).then(data => data.value.reduce<Record<string, string>>((all, row) => ({ ...all, [row.Title]: (row.SettingValue || '').trim() }), {}));
    const own: Record<string, string> = await this._rows;
    if (own.HubUrl) {
      try {
        return await new SupportHubService(this._context, own.HubUrl).getSettings(useCache);
      } catch {
        // Carries on with its own look.
      }
    }
    return {
      ...DEFAULT_SETTINGS,
      organisationName: own.OrganisationName || 'Knowledge Base',
      logoUrl: httpsUrl(own.LogoUrl || '', this._portal),
      accentColour: isColour(own.AccentColour) ? own.AccentColour : ''
    };
  }
}

const quoted = (text: string): string => encodeURIComponent(`'${text.replace(/'/g, "''")}'`);

export class KnowledgeAdminService extends KnowledgeService implements IKnowledgeAdminService {
  public readonly hub: ISupportHubService;
  private readonly _myIds: Record<string, Promise<number>> = {};
  /** Articles this page has already told the approvers about, so that two checks at once don't both do it. */
  private readonly _told: Record<string, boolean> = {};

  public constructor(context: IServiceContext, portalUrl?: string) {
    super(context, portalUrl);
    this.hub = new PortalHub(context, this._portalUrl);
  }

  public async getTemplates(area: IArea): Promise<{ id: number; name: string }[]> {
    return (await this._loadPages(area)).filter(isTemplate).map(page => ({ id: page.Id, name: page.Title || page.FileLeafRef.replace(/\.aspx$/i, '') }))
      .sort((a, b) => a.name.localeCompare(b.name));
  }

  public async getContent(area: IArea, article: IArticle): Promise<{ title: string; canvas: string }> {
    const page = await this._get<{ Title?: string; CanvasContent1?: string }>(`${area.siteUrl}/_api/sitepages/pages(${article.id})`);
    return { title: page.Title || article.title, canvas: page.CanvasContent1 || '' };
  }

  public async createArticle(area: IArea, { title, topicId, templateId }: INewArticle): Promise<string> {
    const pages: string = `${area.siteUrl}/_api/sitepages/pages`;
    const template = templateId
      ? await this._get<{ CanvasContent1?: string; LayoutWebpartsContent?: string }>(`${pages}(${templateId})`)
      : {};
    const { Id: id } = await this._post<{ Id: number }>(pages, { PageLayoutType: 'Article', PromotedState: 0 });
    // SharePoint makes the address from the title the first time it is saved.
    await this._post(`${pages}(${id})/savepage`, {
      Title: title,
      CanvasContent1: template.CanvasContent1 || '[]',
      ...(template.LayoutWebpartsContent && { LayoutWebpartsContent: withTitle(template.LayoutWebpartsContent, title) })
    }, { 'IF-MATCH': '*' });
    if (topicId) {
      // It can also be chosen in the page's details, so the article is still worth opening without it.
      await this._merge(`${this._list(area.siteUrl, PAGES_PATH)}/items(${id})`, { KbTopicId: topicId }).catch(() => undefined);
    }
    const page = await this._get<{ AbsoluteUrl: string }>(`${pages}(${id})`);
    return `${page.AbsoluteUrl}?Mode=Edit`;
  }

  public async publish(area: IArea, article: IArticle): Promise<string | undefined> {
    await this._post(`${area.siteUrl}/_api/sitepages/pages(${article.id})/publish`);
    if (!area.needsApproval) {
      return undefined;
    }
    const latest: IArticle | undefined = (await this.getArticles(area, false)).filter(a => a.id === article.id)[0];
    return latest && this.tellApprovers(area, latest);
  }

  public async tellApprovers(area: IArea, article: IArticle): Promise<string | undefined> {
    const key: string = `${area.key} ${article.id} ${article.version}`;
    if (article.status !== 'Waiting for approval' || article.editorId !== await this._getMyId(area) || this._told[key]) {
      return undefined;
    }
    // Nothing is waited for between checking this and setting it.
    this._told[key] = true;
    try {
      return await this._tellApprovers(area, article);
    } catch (error) {
      delete this._told[key];
      throw error;
    }
  }

  public async approve(area: IArea, article: IArticle, comment: string): Promise<string | undefined> {
    return this._decide(area, article, 'Approved', comment);
  }

  public async sendBack(area: IArea, article: IArticle, comment: string): Promise<string | undefined> {
    return this._decide(area, article, 'Sent back', comment);
  }

  public async getLog(area: IArea): Promise<ILogEntry[]> {
    const data = await this._get<{ value: {
      PageId: number; PageVersion?: string; Decision: LogAction; Remark?: string; Created: string; Author?: { Title?: string; EMail?: string };
    }[] }>(`${this._list(area.siteUrl, LOG_PATH)}/items?$select=PageId,PageVersion,Decision,Remark,Created,Author/Title,Author/EMail&$expand=Author&$orderby=Id desc&$top=1000`);
    return data.value.map(row => ({
      articleId: row.PageId, version: row.PageVersion || '', action: row.Decision, comment: row.Remark || '',
      by: row.Author?.Title || '', email: row.Author?.EMail || '', at: row.Created
    }));
  }

  public async getMembers(area: IArea, role: AreaRole): Promise<IPerson[]> {
    const data = await this._get<{ value: { Title: string; Email?: string; LoginName: string }[] }>(`${this._group(area, role)}/users?$select=Title,Email,LoginName`);
    return data.value.map(user => ({ name: user.Title, email: user.Email || '', key: user.LoginName }));
  }

  public async addMember(area: IArea, role: AreaRole, person: IPerson): Promise<void> {
    await this._post(`${this._group(area, role)}/users`, { LoginName: person.key });
  }

  public async removeMember(area: IArea, role: AreaRole, person: IPerson): Promise<void> {
    await this._post(`${this._group(area, role)}/users/removeByLoginName(@name)?@name=${quoted(person.key)}`);
  }

  public async setNeedsApproval(area: IArea, on: boolean): Promise<void> {
    // 1: everyone who can write there sees drafts, and readers don't.
    await this._merge(this._list(area.siteUrl, PAGES_PATH), { EnableModeration: on, DraftVersionVisibility: 1 });
    this.reload();
  }

  public async canChangeLook(): Promise<boolean> {
    const list = await this._get<{ EffectiveBasePermissions: { Low: string } }>(`${this._list(this._portalUrl, AREAS_PATH)}?$select=EffectiveBasePermissions`);
    return (Number(list.EffectiveBasePermissions.Low) & 0x4) !== 0;
  }

  public async saveLook(area: IArea, look: AreaLook): Promise<void> {
    await this._merge(`${this._list(this._portalUrl, AREAS_PATH)}/items(${area.rowId})`, {
      Title: look.name.trim(), Welcome: look.welcome.trim(), Intro: look.intro.trim(), Colour: look.colour, Contact: look.contact.trim(),
      EmailApprovers: look.emailApprovers ? 'Yes' : 'No'
    });
    this.reload();
  }

  public async vote(area: IArea, article: IArticle, helped: boolean): Promise<void> {
    await this._post(`${this._list(area.siteUrl, FEEDBACK_PATH)}/items`, { Title: article.title.substring(0, 250), PageId: article.id, Helped: helped ? 'Yes' : 'No' });
  }

  public async getVotes(area: IArea): Promise<Record<number, { yes: number; no: number }>> {
    const data = await this._get<{ value: { PageId: number; Helped?: string }[] }>(
      `${this._list(area.siteUrl, FEEDBACK_PATH)}/items?$select=PageId,Helped&$orderby=Id desc&$top=5000`);
    const votes: Record<number, { yes: number; no: number }> = {};
    data.value.forEach(row => {
      const count = votes[row.PageId] = votes[row.PageId] || { yes: 0, no: 0 };
      if (row.Helped === 'Yes') { count.yes++; } else { count.no++; }
    });
    return votes;
  }

  public getMostRead(area: IArea): Promise<string[]> {
    return this._search(area, '', '&sortlist=%27ViewsLifeTime:descending%27');
  }

  public searchInside(area: IArea, text: string): Promise<string[]> {
    const words: string = searchWords(text).slice(0, 8).join(' ');
    return words ? this._search(area, `${words} `, '') : Promise.resolve([]);
  }

  public getSharePointUrl(area: IArea, what: 'topics' | 'articles' | 'templates' | 'areas'): string {
    return what === 'areas' ? `${this._portalUrl}/${AREAS_PATH}`
      : `${area.siteUrl}/${what === 'topics' ? TOPICS_PATH : what === 'templates' ? `${PAGES_PATH}/Forms/ByAuthor.aspx?id=${encodeURIComponent(`${new URL(area.siteUrl).pathname}/${PAGES_PATH}/Templates`)}` : PAGES_PATH}`;
  }

  public reload(): void {
    this._forgetAreas();
  }

  private async _tellApprovers(area: IArea, article: IArticle): Promise<string | undefined> {
    if ((await this.getLog(area)).some(e => e.articleId === article.id && e.version === article.version && e.action === 'Sent')) {
      return undefined;
    }
    await this._log(area, article, 'Sent', '');
    if (!area.emailApprovers) {
      return undefined;
    }
    const mine: string = (await this._getMe(area)).toLowerCase();
    const approvers: IPerson[] = (await this.getMembers(area, 'Approvers')).filter(person => person.email && person.email.toLowerCase() !== mine);
    if (!approvers.length) {
      return 'It’s waiting for approval, but there is nobody else to email about it. An owner can choose approvers in Settings.';
    }
    return this._email(approvers.map(person => person.email), {
      subject: `Article to approve: ${article.title}`,
      heading: 'An article is waiting for you',
      message: `${this._userName()} has sent an article for approval in ${area.name}. Nobody else can see the new version until it’s approved.`,
      button: 'Read and approve',
      footer: `You’re getting this because you approve articles in ${area.name}.`
    }, article, this.getPortalUrl({ area: area.key, view: 'approvals' }));
  }

  private async _decide(area: IArea, article: IArticle, action: 'Approved' | 'Sent back', comment: string): Promise<string | undefined> {
    // Only what was read is approved, not a change that somebody made in the meantime.
    const latest: IArticle | undefined = (await this.getArticles(area, false)).filter(a => a.id === article.id)[0];
    if (!latest || latest.version !== article.version || latest.status !== 'Waiting for approval') {
      throw new Error('This article has changed since you opened this page. Read it again first.');
    }
    const method: string = action === 'Approved' ? 'approve' : 'deny';
    await this._post(`${area.siteUrl}/_api/web/GetFileByServerRelativePath(decodedurl=@path)/${method}(comment=@comment)?@path=${quoted(article.path)}&@comment=${quoted(comment)}`);

    // The decision has been made by now, so nothing after this may look as if it failed.
    try {
      const sender: ILogEntry | undefined = (await this.getLog(area)).filter(e => e.articleId === article.id && e.action === 'Sent')[0];
      await this._log(area, article, action, comment);
      const to: string = sender?.email || (await this._get<{ Email?: string }>(`${area.siteUrl}/_api/web/getuserbyid(${article.editorId})?$select=Email`)).Email || '';
      if (!to || to.toLowerCase() === (await this._getMe(area)).toLowerCase()) {
        return undefined;
      }
      const approved: boolean = action === 'Approved';
      return await this._email([to], {
        subject: `${approved ? 'Approved' : 'Needs changes'}: ${article.title}`,
        heading: approved ? 'Your article has been published' : 'Your article needs some changes',
        message: approved ? `${this._userName()} has approved it, so people can read it now.` : `${this._userName()} has sent it back. Make the changes, then send it for approval again.`,
        button: 'Open the article',
        footer: `You’re getting this because you wrote an article in ${area.name}.`
      }, article, article.url, comment);
    } catch (error) {
      return `That was saved, but the person who wrote it couldn’t be told. ${(error as Error).message}`;
    }
  }

  private async _log(area: IArea, article: IArticle, action: LogAction, comment: string): Promise<void> {
    await this._post(`${this._list(area.siteUrl, LOG_PATH)}/items`, {
      Title: article.title.substring(0, 250), PageId: article.id, PageVersion: article.version, Decision: action, Remark: comment
    });
  }

  /** Returns a message if it couldn't be sent. */
  private async _email(
    to: string[], words: { subject: string; heading: string; message: string; button: string; footer: string }, article: IArticle, link: string, comment?: string
  ): Promise<string | undefined> {
    try {
      const { organisationName, accentColour, logoUrl } = await this.hub.getSettings(true);
      const vars = createHubTheme(accentColour, false).vars as Record<string, string>;
      const logo = await loadLogo(logoUrl);
      const key = 'Assigned to you';
      // Its own wording, in the same design as the other emails. Titles can have brackets in them, which mean something there.
      const text = (value: string): string => value.replace(/[{}]/g, '');
      const { subject, html } = buildEmail(key, [{
        Title: key, EmailSubject: text(words.subject), Heading: text(words.heading), Message: text(words.message), ButtonText: words.button, Footer: text(words.footer)
      }], {
        audience: 'staff', tag: '', title: article.title, words: {}, link,
        quote: comment ? { by: this._userName(), at: '', text: comment } : undefined,
        details: { Topic: article.topic, Summary: article.summary }
      }, { organisation: organisationName, colour: vars['--hub-accent'], textColour: vars['--hub-on-accent'], logo });
      const client = await this._context.msGraphClientFactory.getClient('3');
      await client.api('/me/sendMail').post({
        message: {
          subject, body: { contentType: 'HTML', content: html }, toRecipients: to.map(address => ({ emailAddress: { address } })),
          attachments: logo && html.indexOf(`cid:${LOGO_ID}`) !== -1 ? [{
            '@odata.type': '#microsoft.graph.fileAttachment', name: 'logo.png', contentType: 'image/png', contentBytes: logo.content, contentId: LOGO_ID, isInline: true
          }] : []
        },
        saveToSentItems: true
      });
      return undefined;
    } catch (error) {
      return `That was saved, but the email about it couldn’t be sent. ${explainMailError(error)}`;
    }
  }

  /** The addresses of pages that SharePoint's search finds. It only gives people what they can open. */
  private async _search(area: IArea, words: string, more: string): Promise<string[]> {
    interface IRow { Cells: { Key: string; Value: string }[] }
    const query: string = `${words}Path:"${area.siteUrl}/${PAGES_PATH}" FileExtension:aspx`;
    const response: SPHttpClientResponse = await this._context.spHttpClient.get(
      `${area.siteUrl}/_api/search/query?querytext=${quoted(query)}&selectproperties=%27Path%27&rowlimit=30&trimduplicates=false${more}`,
      SPHttpClient.configurations.v1, { headers: { 'odata-version': '3.0', accept: 'application/json;odata=nometadata' } }
    );
    const data = await this._read<{ PrimaryQueryResult?: { RelevantResults?: { Table?: { Rows?: IRow[] } } } }>(response);
    return (data.PrimaryQueryResult?.RelevantResults?.Table?.Rows || [])
      .map(row => row.Cells.filter(cell => cell.Key === 'Path')[0]?.Value || '').filter(Boolean);
  }

  private _group(area: IArea, role: AreaRole): string {
    return `${area.siteUrl}/_api/web/sitegroups/getbyname('${encodeURIComponent(`${area.setUpAs} ${role}`.replace(/'/g, "''"))}')`;
  }

  /** People have a different number on each site. */
  private _getMyId(area: IArea): Promise<number> {
    this._myIds[area.key] = this._myIds[area.key] || this._get<{ Id: number }>(`${area.siteUrl}/_api/web/currentuser?$select=Id`).then(me => me.Id);
    this._myIds[area.key].catch(() => { delete this._myIds[area.key]; });
    return this._myIds[area.key];
  }

  private async _getMe(area: IArea): Promise<string> {
    return (await this._get<{ Email?: string }>(`${area.siteUrl}/_api/web/currentuser?$select=Email`)).Email || '';
  }

  private _userName(): string {
    return this._context.pageContext.user?.displayName || 'Someone';
  }

  private _merge(url: string, fields: Record<string, unknown>): Promise<void> {
    return this._post(url, fields, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
  }
}

/** The title at the top of a page is also in its header, which is copied from the template. */
export function withTitle(layout: string, title: string): string {
  try {
    const parts: { properties?: { title?: string; authorByline?: unknown[]; authors?: unknown[] } }[] = JSON.parse(layout);
    parts.forEach(part => { if (part.properties) { Object.assign(part.properties, { title, authorByline: [], authors: [] }); } });
    return JSON.stringify(parts);
  } catch {
    return layout;
  }
}
