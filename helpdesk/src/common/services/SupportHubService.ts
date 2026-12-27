import { SPHttpClient, type SPHttpClientResponse, type MSGraphClientFactory } from '@microsoft/sp-http';
import type { IAttachment } from './attachments';
import { isColour } from '../theme';
import { readStored, store } from './unread';
import {
  DEFAULT_EQUIPMENT,
  DEFAULT_SETTINGS,
  IN_PROGRESS,
  isAudioVisual,
  RESOLVED,
  TEAMS,
  WAITING,
  type IFormChoices,
  type IHubSettings,
  type ISavedRequest,
  type ISupportHubService,
  type ISupportRequest,
  type ITeam,
  type ITrackedRequest,
  type IUpdate,
  type TeamKey
} from './ISupportHubService';

export const DEFAULT_SITE_URL: string = '/sites/SupportHub';

const SETTINGS_LIST: string = 'Support Hub Settings';
const SETTINGS_CACHE_MS: number = 5 * 60 * 1000;

interface ISettingRow {
  Id: number;
  Title: string;
  SettingValue?: string;
}

/** The parts of the SPFx context the service needs. Web parts and extensions both have them. */
export interface IServiceContext {
  spHttpClient: SPHttpClient;
  msGraphClientFactory: MSGraphClientFactory;
  pageContext: { web: { absoluteUrl: string } };
}

/** Returns the URL only if it is https, so a bad setting can't become a javascript: link. */
export function httpsUrl(value: string, base?: string): string {
  if (!value) {
    return '';
  }
  try {
    const url: URL = new URL(value, base);
    return url.protocol === 'https:' ? url.href : '';
  } catch {
    return '';
  }
}

export interface IItemVersion {
  VersionId: number;
  Created: string;
  Updates?: string;
  Status?: string;
  Editor?: { LookupId?: number; LookupValue?: string };
  Author?: { LookupId?: number; LookupValue?: string; Email?: string };
  AssignedTo?: { LookupValue?: string };
}

const MINUTE: number = 60000;
const toTime = (value: string): number => new Date(/(z|[+-]\d\d:?\d\d)$/i.test(value) ? value : `${value}Z`).getTime();

/**
 * SharePoint gives the dates of an item's versions shifted by the site's own time zone, so on a site set to US Pacific
 * time they are 8 hours ahead. The item's created and modified dates are right, and belong to its first and latest
 * versions, so the shift can be worked out from those. Expects the versions newest first.
 */
export function correctVersionDates(versions: IItemVersion[], item: { Created: string; Modified: string }): IItemVersion[] {
  const shift = (version: IItemVersion, actual: string): number | undefined => {
    const difference: number = toTime(version.Created) - toTime(actual);
    // Time zones are whole quarters of an hour. Anything else means the two dates aren't for the same change.
    const rounded: number = Math.round(difference / (15 * MINUTE)) * 15 * MINUTE;
    return Math.abs(difference - rounded) <= 2 * MINUTE && Math.abs(rounded) <= 14 * 60 * MINUTE ? rounded : undefined;
  };
  const oldest: IItemVersion | undefined = versions[versions.length - 1];
  const first: number | undefined = oldest?.VersionId === 512 ? shift(oldest, item.Created) : undefined;
  const latest: number | undefined = versions.length ? shift(versions[0], item.Modified) : undefined;
  // The two only differ, by an hour, if the clocks have changed in between. Then use whichever is nearer.
  const clocksChanged: boolean = first !== undefined && latest !== undefined && Math.abs(first - latest) === 60 * MINUTE;
  const middle: number = (toTime(item.Created) + toTime(item.Modified)) / 2;

  return versions.map(version => {
    const time: number = toTime(version.Created);
    const base: number = first ?? latest ?? 0;
    return { ...version, Created: new Date(time - (clocksChanged && time - base > middle ? latest! : base)).toISOString() };
  });
}

export const byReporter = (version: IItemVersion): boolean => version.Editor?.LookupId === version.Author?.LookupId;

/** Line at the top of emails to the person, so that the quoted email under their reply can be cut off. */
export const REPLY_ABOVE: string = '--- Reply above this line ---';

/** Leaves only what someone typed in an email, without the emails quoted underneath it. */
export function cleanEmail(raw: string): string {
  const text: string = raw.replace(/\r\n?/g, '\n');
  const quoted: RegExp[] = [
    /-{2,}\s*Reply above this line/i,
    /^\s*-{2,}\s*(Original Message|Forwarded message)/im,
    /^\s*_{10,}\s*$/m,
    /^\s*\*?From:\*?\s.*\n(?:.*\n){0,3}?\s*\*?(Sent|Date|To|Subject):/im,
    /^\s*On .{5,200}\bwrote:\s*$/im,
    /^\s*>/m
  ];
  const end: number = quoted.reduce((first, pattern) => {
    const at: number = text.search(pattern);
    return at === -1 ? first : Math.min(first, at);
  }, text.length);
  return text.substring(0, end)
    .replace(/[\u200b\ufeff]/g, '')
    .replace(/\u00a0/g, ' ')
    .replace(/^\s*(Get Outlook for \w+|Sent from my \w+).*$/gim, '')
    .replace(/[ \t]+$/gm, '')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/**
 * Who wrote an entry and what it says. The email flow saves replies from its own account, starting with a line
 * such as [Email from Sam Reid <sam@contoso.com>], so the real author is read from there.
 */
export function readEntry(version: IItemVersion): { author: string; text: string; mine: boolean; byEmail: boolean } {
  const text: string = (version.Updates || '').trim();
  const mine: boolean = byReporter(version);
  const email = /^\[Email from (.+?) <([^>]+)>\]\s*([\s\S]*)$/.exec(text);
  if (email) {
    const isReporter: boolean = email[1] === version.Author?.LookupValue
      || email[2].toLowerCase() === (version.Author?.Email || '').toLowerCase();
    // Someone typing that line into their own request can't pass it off as coming from the team.
    if (!mine || isReporter) {
      return { author: email[1], text: cleanEmail(email[3]) || '(The email had no text.)', mine: isReporter, byEmail: true };
    }
  }
  return { author: version.Editor?.LookupValue || 'Unknown', text, mine, byEmail: false };
}

/** Makes names valid for SharePoint, and unique because phones often call every photo image.jpg. */
export function attachmentNames(names: string[]): string[] {
  const used: Set<string> = new Set();
  return names.map((original, index) => {
    let name: string = original.replace(/[#%*:<>?/\\|"']/g, '_');
    if (used.has(name.toLowerCase())) {
      name = `${index + 1}-${name}`;
    }
    used.add(name.toLowerCase());
    return name;
  });
}

function toBytes(base64: string): ArrayBuffer {
  const binary: string = atob(base64);
  const bytes: Uint8Array<ArrayBuffer> = new Uint8Array(new ArrayBuffer(binary.length));
  for (let i: number = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

export function emailBody(request: ISupportRequest, link?: string): string {
  const lines: string[] = [
    `Name: ${request.name} (${request.email})`,
    `Classroom / office / location: ${request.location}`,
    `Category: ${request.category}`
  ];
  if (isAudioVisual(request.category)) {
    lines.push(`Audio visual equipment: ${request.equipment}`);
  }
  lines.push(`Priority: ${request.priority}`, `Subject: ${request.subject}`, '', 'What’s the problem?', request.description);
  if (request.attachments.length) {
    lines.push('', `Attachments: ${request.attachments.map(a => a.name).join(', ')}`);
  }
  if (link) {
    lines.push('', `Open the request: ${link}`);
  }
  return lines.join('\n');
}

/** Why Microsoft 365 wouldn't send an email, for the person who tried. */
export function explainMailError(error: unknown): string {
  const { statusCode, code, message } = (error || {}) as { statusCode?: number; code?: string; message?: string };
  const text: string = `${code || ''} ${message || ''}`;
  if (/mailbox/i.test(text)) {
    return 'Your account doesn’t have a mailbox to send from.';
  }
  if (statusCode === 401 || statusCode === 403 || /AADSTS65001|consent|AccessDenied/i.test(text)) {
    return 'Sending email hasn’t been approved yet. An administrator needs to approve Mail.Send, then reopen this page.';
  }
  return `Microsoft 365 said: ${message || code || 'nothing about why'}`;
}

/** The address someone signs in with, from a SharePoint login name such as i:0#.f|membership|sam@contoso.com. */
export function signInAddress(loginName: string | undefined): string {
  const address: string = (loginName || '').split('|').pop() || '';
  return address.indexOf('@') > 0 && address.indexOf('#') === -1 ? address : '';
}

export class SupportHubService implements ISupportHubService {
  protected readonly _siteUrl: string;
  /** Where each team's list is. Set from the settings; the Support Hub site until then. */
  protected _teamSites: Record<TeamKey, string>;
  protected _teams: Record<TeamKey, ITeam> = TEAMS;
  /** Empty until the Helpdesk page has been set up. */
  protected _helpdeskUrl: string = '';
  private readonly _myIds: Record<string, Promise<number>> = {};
  protected _teamEmails: Record<TeamKey, string> = { it: '', siteTeam: '' };

  public constructor(protected readonly _context: IServiceContext, siteUrl?: string) {
    this._siteUrl = new URL(siteUrl || DEFAULT_SITE_URL, _context.pageContext.web.absoluteUrl).href.replace(/\/+$/, '');
    this._teamSites = { it: this._siteUrl, siteTeam: this._siteUrl };
  }

  public async getSettings(useCache: boolean = false): Promise<IHubSettings> {
    const cacheKey: string = `support-hub-settings:${this._siteUrl}`;
    const cached = useCache ? readStored<{ at: number; rows: ISettingRow[] }>(() => sessionStorage, cacheKey) : undefined;
    const rows: ISettingRow[] = cached && Date.now() - cached.at < SETTINGS_CACHE_MS ? cached.rows : await this._getSettingRows();
    store(() => sessionStorage, cacheKey, rows === cached?.rows ? cached : { at: Date.now(), rows });

    const values: Map<string, string> = new Map();
    rows.forEach(row => values.set(row.Title, (row.SettingValue || '').trim()));
    const text = (name: string, fallback: string): string => values.get(name) || fallback;
    const team = (key: TeamKey, prefix: string): ITeam => {
      const name: string = text(`${prefix}Name`, TEAMS[key].name);
      return {
        ...TEAMS[key],
        name,
        description: text(`${prefix}Description`, TEAMS[key].description),
        sentenceName: name === TEAMS[key].name ? TEAMS[key].sentenceName : name
      };
    };

    this._teamSites = {
      it: this._teamSite(values.get('ITSiteUrl')),
      siteTeam: this._teamSite(values.get('SiteTeamSiteUrl'))
    };
    this._teams = { it: team('it', 'ITSupport'), siteTeam: team('siteTeam', 'SiteTeam') };

    this._helpdeskUrl = httpsUrl(values.get('HelpdeskUrl') || '', this._siteUrl);

    this._teamEmails = { it: text('ITSupportEmail', ''), siteTeam: text('SiteTeamEmail', '') };

    const appearance: string = text('Appearance', DEFAULT_SETTINGS.appearance);
    return {
      logoUrl: httpsUrl(values.get('LogoUrl') || '', this._siteUrl),
      organisationName: text('OrganisationName', DEFAULT_SETTINGS.organisationName),
      teamEmails: this._teamEmails,
      siteTeamUrl: httpsUrl(values.get('SiteTeamUrl') || ''),
      trackRequests: text('TrackRequests', '').toLowerCase() !== 'no',
      accentColour: isColour(values.get('AccentColour')) ? values.get('AccentColour')! : '',
      appearance: appearance === 'Light' || appearance === 'Dark' ? appearance : 'Auto',
      tabText: text('TabText', DEFAULT_SETTINGS.tabText),
      welcomeTitle: text('WelcomeTitle', DEFAULT_SETTINGS.welcomeTitle),
      requestsLabel: text('RequestsLabel', DEFAULT_SETTINGS.requestsLabel),
      teams: this._teams
    };
  }

  public async canCustomise(): Promise<boolean> {
    const list = await this._get<{ EffectiveBasePermissions: { Low: string } }>(
      `${this._listUrl(this._siteUrl, SETTINGS_LIST)}?$select=EffectiveBasePermissions`
    );
    // Manage permissions: owners and administrators have this, but site members don't.
    return (Number(list.EffectiveBasePermissions.Low) & 0x2000000) !== 0;
  }

  public async saveSettings(settings: IHubSettings): Promise<void> {
    const values: Record<string, string> = {
      LogoUrl: settings.logoUrl,
      OrganisationName: settings.organisationName,
      AccentColour: settings.accentColour,
      Appearance: settings.appearance,
      TabText: settings.tabText,
      WelcomeTitle: settings.welcomeTitle,
      RequestsLabel: settings.requestsLabel,
      ITSupportName: settings.teams.it.name,
      ITSupportDescription: settings.teams.it.description,
      ITSupportEmail: settings.teamEmails.it,
      SiteTeamName: settings.teams.siteTeam.name,
      SiteTeamDescription: settings.teams.siteTeam.description,
      SiteTeamEmail: settings.teamEmails.siteTeam,
      SiteTeamUrl: settings.siteTeamUrl
    };
    const listUrl: string = this._listUrl(this._siteUrl, SETTINGS_LIST);
    const existing: ISettingRow[] = await this._getSettingRows();
    for (const name of Object.keys(values)) {
      const value: string = values[name].trim();
      const row: ISettingRow | undefined = existing.filter(r => r.Title === name)[0];
      if (row && (row.SettingValue || '') !== value) {
        await this._merge(`${listUrl}/items(${row.Id})`, { SettingValue: value });
      } else if (!row && value) {
        this._check(await this._context.spHttpClient.post(`${listUrl}/items`, SPHttpClient.configurations.v1,
          { body: JSON.stringify({ Title: name, SettingValue: value }) }));
      }
    }
  }

  public async uploadLogo(file: File): Promise<string> {
    this._check(await this._context.spHttpClient.post(`${this._siteUrl}/_api/web/lists/EnsureSiteAssetsLibrary`, SPHttpClient.configurations.v1, {}));
    // A new name each time, so nobody keeps seeing the old logo from their browser's cache.
    const extension: string = (/\.[a-z0-9]+$/i.exec(file.name) || ['.png'])[0].toLowerCase();
    const name: string = `support-hub-logo-${Date.now()}${extension}`;
    const folder: string = `${new URL(this._siteUrl).pathname}/SiteAssets`;
    this._check(await this._context.spHttpClient.post(
      `${this._siteUrl}/_api/web/GetFolderByServerRelativeUrl('${folder}')/Files/add(url='${name}',overwrite=true)`,
      SPHttpClient.configurations.v1,
      { body: file }
    ));
    return `${folder}/${name}`;
  }

  public getListUrl(team: TeamKey): string {
    return `${this._teamSites[team]}/${TEAMS[team].listPath}`;
  }

  public async getFormChoices(team: TeamKey): Promise<IFormChoices> {
    const choices: Map<string, string[]> = new Map();
    try {
      const data = await this._get<{ value: { InternalName: string; Choices?: string[] }[] }>(
        `${this._teamListUrl(team)}/fields?$filter=InternalName eq 'Category' or InternalName eq 'Equipment'`
      );
      data.value.forEach(field => choices.set(field.InternalName, field.Choices || []));
    } catch {
      // The built-in choices below keep the form usable, for example when requests are only emailed.
    }
    const pick = (column: string, fallback: string[]): string[] => choices.get(column)?.length ? choices.get(column)! : fallback;
    return {
      categories: pick('Category', TEAMS[team].defaultCategories),
      equipment: pick('Equipment', DEFAULT_EQUIPMENT)
    };
  }

  public async sendSupportRequest(team: TeamKey, request: ISupportRequest, to: string, savedId?: number): Promise<void> {
    await this._sendMail(to, {
      subject: `[${this._teams[team].name}${savedId === undefined ? '' : ` #${savedId}`}] ${request.subject} - ${request.location}`,
      // Plain text, so nothing the user types can be read as HTML.
      body: { contentType: 'Text', content: emailBody(request, savedId === undefined ? undefined : this._requestLink(team, savedId)) },
      attachments: request.attachments.map(a => ({
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: a.name,
        contentType: a.contentType,
        contentBytes: a.content
      }))
    });
  }

  public async saveRequest(team: TeamKey, request: ISupportRequest): Promise<ISavedRequest> {
    const { Id: id } = await this._addItem(team, {
      Title: request.subject,
      Location: request.location,
      Category: request.category,
      // Only the IT list has this column.
      ...(team === 'it' && { Equipment: request.equipment }),
      Priority: request.priority,
      Description: request.description
    });

    return { id, attachmentsSaved: await this._uploadAttachments(team, id, request.attachments) };
  }

  public async getMyRequests(team: TeamKey): Promise<ITrackedRequest[]> {
    // User IDs differ between sites, so look it up on the team's own site.
    const me = await this._getMyId(this._teamSites[team]);
    const load = (extra: string): Promise<{ value: Record<string, string | number | null>[] }> => this._get(
      `${this._teamListUrl(team)}/items` +
      `?$select=Id,Title,Status,Created,Modified,EditorId,Location,Category,Description${team === 'it' ? ',Equipment' : ''}${extra}` +
      `&$filter=AuthorId eq ${me}&$orderby=Id desc&$top=500`
    );
    // The Helpdesk adds this column, so it isn't there until that has been set up.
    const data = await load(',NewForUser').catch(() => load(''));
    const text = (value: string | number | null): string => value ? String(value) : '';
    return data.value.map(item => ({
      team,
      id: Number(item.Id),
      subject: text(item.Title),
      status: text(item.Status) || 'New',
      created: text(item.Created),
      modified: text(item.Modified),
      location: text(item.Location),
      category: text(item.Category),
      equipment: text(item.Equipment),
      description: text(item.Description),
      lastChangedByMe: item.EditorId === me,
      newForUser: item.NewForUser === 'Yes'
    }));
  }

  public async getUpdates(request: ITrackedRequest): Promise<IUpdate[]> {
    // An append-only column keeps each entry in the version it was added in.
    return (await this._getVersions(request))
      .filter(version => !!version.Updates?.trim())
      .map(version => ({
        id: String(version.VersionId),
        ...readEntry(version),
        created: version.Created
      }));
  }

  public async getLatestTeamActivity(request: ITrackedRequest): Promise<string | undefined> {
    const versions: IItemVersion[] = await this._getVersions(request);
    const latest: IItemVersion | undefined = versions.filter((version, index) => {
      const previous: IItemVersion | undefined = versions[index + 1];
      return !readEntry(version).mine && (!!version.Updates?.trim() || (!!previous && previous.Status !== version.Status));
    })[0];
    return latest?.Created;
  }

  public async addUpdate(request: ITrackedRequest, text: string): Promise<void> {
    const url: string = this._itemUrl(request.team, request.id);
    const fields: Record<string, string> = { Updates: text };
    if (request.status === WAITING) {
      fields.Status = IN_PROGRESS;
    }
    try {
      // Puts the request at the top of the team's queue in the Helpdesk.
      await this._merge(url, { ...fields, NewReply: 'Yes' });
    } catch {
      // Lists made before the Helpdesk don't have that column.
      await this._merge(url, { Updates: text });
    }
  }

  public async clearNew(request: ITrackedRequest): Promise<void> {
    await this._merge(this._itemUrl(request.team, request.id), { NewForUser: '' });
  }

  public async closeRequest(request: ITrackedRequest, reason: string): Promise<void> {
    const url: string = this._itemUrl(request.team, request.id);
    const fields: Record<string, string> = {
      Status: RESOLVED,
      Updates: reason || 'I’ve closed this request.',
      // Stops the flow emailing people about closing their own request.
      NotifiedVersion: String(await this._getVersionId(url) + 512)
    };
    try {
      await this._merge(url, { ...fields, ResolvedDate: new Date().toISOString(), NewReply: '' });
    } catch {
      // Lists made before the Helpdesk don't have those columns.
      await this._merge(url, fields);
    }
  }

  public async emailUpdate(request: ITrackedRequest, text: string, to: string, closed: boolean = false): Promise<void> {
    await this._sendMail(to, {
      subject: `[${this._teams[request.team].name} #${request.id}] ${closed ? 'Closed' : 'Update'}: ${request.subject}`,
      body: {
        contentType: 'Text',
        content: `${text}\n\nStatus: ${closed ? RESOLVED : request.status}\nLocation: ${request.location}\n\nOpen the request: ${this._requestLink(request.team, request.id)}`
      }
    });
  }

  /** Returns false if any of them couldn't be added. */
  protected async _uploadAttachments(team: TeamKey, id: number, attachments: IAttachment[]): Promise<boolean> {
    // One at a time: SharePoint rejects parallel uploads to the same item.
    const names: string[] = attachmentNames(attachments.map(a => a.name));
    let saved: boolean = true;
    for (let i: number = 0; i < names.length; i++) {
      try {
        const response: SPHttpClientResponse = await this._context.spHttpClient.post(
          `${this._itemUrl(team, id)}/AttachmentFiles/add(FileName='${encodeURIComponent(names[i])}')`,
          SPHttpClient.configurations.v1,
          { body: toBytes(attachments[i].content) }
        );
        saved = saved && response.ok;
      } catch {
        saved = false;
      }
    }
    return saved;
  }

  protected async _getSettingRows(): Promise<ISettingRow[]> {
    const data = await this._get<{ value: ISettingRow[] }>(
      `${this._listUrl(this._siteUrl, SETTINGS_LIST)}/items?$select=Id,Title,SettingValue&$top=100`
    );
    return data.value;
  }

  /** Asks once for each site, because it doesn't change. */
  private _getMyId(siteUrl: string): Promise<number> {
    if (!this._myIds[siteUrl]) {
      this._myIds[siteUrl] = this._get<{ Id: number }>(`${siteUrl}/_api/web/currentuser?$select=Id`).then(me => me.Id);
      this._myIds[siteUrl].catch(() => { delete this._myIds[siteUrl]; });
    }
    return this._myIds[siteUrl];
  }

  /** The current version of an item: 512 for 1.0, 1024 for 2.0 and so on. */
  protected async _getVersionId(url: string): Promise<number> {
    const item = await this._get<{ OData__UIVersionString: string }>(`${url}?$select=OData__UIVersionString`);
    return parseInt(item.OData__UIVersionString, 10) * 512;
  }

  /** Newest first. */
  protected async _getVersions(request: ITrackedRequest): Promise<IItemVersion[]> {
    const url: string = this._itemUrl(request.team, request.id);
    const [data, item] = await Promise.all([
      this._get<{ value: IItemVersion[] }>(`${url}/versions?$top=500`),
      this._get<{ Created: string; Modified: string }>(`${url}?$select=Created,Modified`)
    ]);
    return correctVersionDates(data.value.sort((a, b) => b.VersionId - a.VersionId), item);
  }

  protected async _merge(url: string, fields: Record<string, unknown>): Promise<void> {
    this._check(await this._context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
      body: JSON.stringify(fields)
    }));
  }

  protected async _sendMail(to: string, message: Record<string, unknown>, replyTo?: string): Promise<void> {
    if (!to) {
      throw new Error('SharePoint has no email address for them.');
    }
    try {
      const client = await this._context.msGraphClientFactory.getClient('3');
      await client.api('/me/sendMail').post({
        message: {
          ...message,
          toRecipients: [{ emailAddress: { address: to } }],
          ...(replyTo && { replyTo: [{ emailAddress: { address: replyTo } }] })
        },
        saveToSentItems: true
      });
    } catch (error) {
      throw new Error(explainMailError(error));
    }
  }

  /** Only sites in this tenant are used; anything else falls back to the Support Hub site. */
  protected _teamSite(value: string | undefined): string {
    const url: string = httpsUrl(value || '', this._siteUrl).replace(/\/+$/, '');
    return url && new URL(url).origin === new URL(this._siteUrl).origin ? url : this._siteUrl;
  }

  protected _requestLink(team: TeamKey, id: number): string {
    return this._helpdeskUrl
      ? `${this._helpdeskUrl}?team=${team}&request=${id}`
      : `${this._teamSites[team]}/${TEAMS[team].listPath}/DispForm.aspx?ID=${id}`;
  }

  protected _itemUrl(team: TeamKey, id: number): string {
    return `${this._teamListUrl(team)}/items(${id})`;
  }

  protected _teamListUrl(team: TeamKey): string {
    return this._listUrl(this._teamSites[team], TEAMS[team].listTitle);
  }

  protected _listUrl(siteUrl: string, title: string): string {
    return `${siteUrl}/_api/web/lists/getByTitle('${encodeURIComponent(title)}')`;
  }

  protected async _get<T>(url: string): Promise<T> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    return this._read<T>(response);
  }

  protected async _addItem(team: TeamKey, fields: Record<string, unknown>): Promise<{ Id: number }> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.post(
      `${this._teamListUrl(team)}/items`,
      SPHttpClient.configurations.v1,
      { body: JSON.stringify(fields) }
    );
    return this._read<{ Id: number }>(response);
  }

  protected _check(response: SPHttpClientResponse): void {
    if (!response.ok) {
      throw new Error(`SharePoint returned ${response.status} ${response.statusText}`);
    }
  }

  protected async _read<T>(response: SPHttpClientResponse): Promise<T> {
    this._check(response);
    return response.json();
  }
}
