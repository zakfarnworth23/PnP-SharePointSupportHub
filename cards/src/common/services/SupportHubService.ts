import { SPHttpClient, type SPHttpClientResponse, type MSGraphClientFactory } from '@microsoft/sp-http';
import type { IAttachment } from './attachments';
import { createHubTheme, isColour } from '../theme';
import { buildEmail, isTurnedOn, LOGO_ID, type EmailKey, type IEmailContent, type IEmailRow } from './emails';
import { loadLogo, type IEmailLogo } from './logo';
import type { IKnowledgeService } from './IKnowledgeService';
import { KnowledgeService } from './KnowledgeService';
import { readStored, requestKey, store } from './unread';
import {
  DEFAULT_EQUIPMENT,
  DEFAULT_SETTINGS,
  IN_PROGRESS,
  isAudioVisual,
  ONLY_SITE,
  OPEN_REQUEST,
  OPEN_TEAM,
  RESOLVED,
  siteName,
  TEAMS,
  WAITING,
  type IFormChoices,
  type IHubSettings,
  type IPerson,
  type IRequestRef,
  type ISavedRequest,
  type ISite,
  type ISupportHubService,
  type ISupportRequest,
  type ITeam,
  type ITrackedRequest,
  type IUpdate,
  type TeamKey
} from './ISupportHubService';

export const DEFAULT_SITE_URL: string = '/sites/SupportHub';

const SETTINGS_LIST: string = 'Support Hub Settings';
const SITES_PATH: string = 'Lists/SupportHubSites';
const EMAILS_PATH: string = 'Lists/SupportHubEmails';
const SETTINGS_CACHE_MS: number = 5 * 60 * 1000;
const ACCESS_CACHE_MS: number = 10 * 60 * 1000;
/** What the installer puts in the first site's row. */
const FIRST_SITE: string = 'Main';
export const CAN_VIEW: number = 0x1;
const CAN_ADD: number = 0x2;

export interface ISiteRow {
  Id: number;
  Title?: string;
  /** Filled in by the installer once the site's lists are ready. */
  SetUpAs?: string;
  InUse?: string;
  ITSupportEmail?: string;
  SiteTeamEmail?: string;
  SendFrom?: string;
}

/** The end of the addresses of a site's lists. The installer works it out in the same way. */
export const siteKey = (setUpAs: string): string => setUpAs.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');

/** Turns the rows of the Support Hub Sites list into the sites that are ready to use. */
export function readSites(rows: ISiteRow[], mainEmails: Record<TeamKey, string>): ISite[] {
  const isNo = (value: string | undefined): boolean => (value || '').trim().toLowerCase() === 'no';
  const sites: ISite[] = rows
    .filter(row => row.SetUpAs?.trim() && row.Title?.trim() && !isNo(row.InUse))
    .sort((a, b) => Number(b.SetUpAs === FIRST_SITE) - Number(a.SetUpAs === FIRST_SITE) || a.Id - b.Id)
    .map(row => ({
      key: row.SetUpAs === FIRST_SITE ? '' : siteKey(row.SetUpAs!),
      name: row.Title!.trim(),
      setUpAs: row.SetUpAs!.trim(),
      // A site without its own address uses the main one.
      teamEmails: { it: row.ITSupportEmail?.trim() || mainEmails.it, siteTeam: row.SiteTeamEmail?.trim() || mainEmails.siteTeam },
      sendFromTeam: (row.SendFrom || '').trim().toLowerCase() !== 'staff member'
    }));
  return sites.length ? sites : [{ ...ONLY_SITE, teamEmails: mainEmails }];
}

interface ISettingRow {
  Id: number;
  Title: string;
  SettingValue?: string;
}

/** The parts of the SPFx context the service needs. Web parts and extensions both have them. */
export interface IServiceContext {
  spHttpClient: SPHttpClient;
  msGraphClientFactory: MSGraphClientFactory;
  pageContext: { web: { absoluteUrl: string }; user?: { displayName: string; loginName?: string } };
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

/** True if Microsoft 365 said no, for example because the user can't send as the team's address. */
export function wasRefused(error: unknown): boolean {
  const { statusCode, code, message } = (error || {}) as { statusCode?: number; code?: string; message?: string };
  return statusCode === 401 || statusCode === 403 || /SendAs|SendOnBehalf|AccessDenied|consent|AADSTS65001/i.test(`${code || ''} ${message || ''}`);
}

/** Why Microsoft 365 wouldn't send an email, for the person who tried. */
export function explainMailError(error: unknown): string {
  const { statusCode, code, message } = (error || {}) as { statusCode?: number; code?: string; message?: string };
  const text: string = `${code || ''} ${message || ''}`;
  if (/mailbox/i.test(text)) {
    return 'Your account doesn’t have a mailbox to send from.';
  }
  if (wasRefused({ statusCode, code, message })) {
    return 'Sending email hasn’t been approved yet. An administrator needs to approve Mail.Send, then reopen this page.';
  }
  return `Microsoft 365 said: ${message || code || 'nothing about why'}`;
}

/** Who a request is really from, when someone else put it in the list. */
export function parsePerson(value: string | undefined): IPerson | undefined {
  try {
    const person: IPerson = JSON.parse(value || '');
    return person.name && person.email && person.key ? { name: person.name, email: person.email, key: person.key } : undefined;
  } catch {
    return undefined;
  }
}

/** The people copied in, from the list's Cc column. */
export function readCc(value: unknown): string[] {
  return String(value || '').split(';').map(address => address.trim().toLowerCase())
    .filter((address, index, all) => address.indexOf('@') > 0 && all.indexOf(address) === index);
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
  protected _sites: ISite[] = [ONLY_SITE];
  private _brand: { logoUrl: string; organisation: string; accent: string } = { logoUrl: '', organisation: DEFAULT_SETTINGS.organisationName, accent: '' };
  private _logo: { url: string; loading: Promise<IEmailLogo | undefined> } | undefined;
  private _emails: { at: number; loading: Promise<IEmailRow[]> } | undefined;
  private _knowledge: { url: string; service: IKnowledgeService } | undefined;
  private readonly _access: Record<string, { at: number; low: Promise<number> }> = {};

  public constructor(protected readonly _context: IServiceContext, siteUrl?: string) {
    this._siteUrl = new URL(siteUrl || DEFAULT_SITE_URL, _context.pageContext.web.absoluteUrl).href.replace(/\/+$/, '');
    this._teamSites = { it: this._siteUrl, siteTeam: this._siteUrl };
  }

  public async getSettings(useCache: boolean = false): Promise<IHubSettings> {
    const cacheKey: string = `support-hub-settings-2:${this._siteUrl}`;
    let saved = useCache ? readStored<{ at: number; rows: ISettingRow[]; sites: ISiteRow[] }>(() => sessionStorage, cacheKey) : undefined;
    if (!saved || Date.now() - saved.at >= SETTINGS_CACHE_MS) {
      const [settingRows, siteRows] = await Promise.all([this._getSettingRows(), this._getSiteRows()]);
      saved = { at: Date.now(), rows: settingRows, sites: siteRows };
      store(() => sessionStorage, cacheKey, saved);
    }
    const { rows } = saved;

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

    // Its installer fills this in. Only a site in this tenant is used.
    const knowledgeUrl: string = httpsUrl(values.get('KnowledgeUrl') || '', this._siteUrl);
    if (!knowledgeUrl || new URL(knowledgeUrl).origin !== new URL(this._siteUrl).origin) {
      this._knowledge = undefined;
    } else if (this._knowledge?.url !== knowledgeUrl) {
      this._knowledge = { url: knowledgeUrl, service: new KnowledgeService(this._context, knowledgeUrl) };
    }

    const teamEmails: Record<TeamKey, string> = { it: text('ITSupportEmail', ''), siteTeam: text('SiteTeamEmail', '') };
    this._sites = readSites(saved.sites, teamEmails);

    const appearance: string = text('Appearance', DEFAULT_SETTINGS.appearance);
    this._brand = {
      logoUrl: httpsUrl(values.get('LogoUrl') || '', this._siteUrl),
      organisation: text('OrganisationName', DEFAULT_SETTINGS.organisationName),
      accent: isColour(values.get('AccentColour')) ? values.get('AccentColour')! : ''
    };
    return {
      sites: this._sites,
      logoUrl: this._brand.logoUrl,
      organisationName: this._brand.organisation,
      teamEmails,
      siteTeamUrl: httpsUrl(values.get('SiteTeamUrl') || ''),
      trackRequests: text('TrackRequests', '').toLowerCase() !== 'no',
      accentColour: this._brand.accent,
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

  public getKnowledge(): IKnowledgeService | undefined {
    return this._knowledge?.service;
  }

  public getPanelUrl({ team, request }: { team?: TeamKey; request?: string }): string {
    return `${this._siteUrl}${request ? `?${OPEN_REQUEST}=${encodeURIComponent(request)}` : team ? `?${OPEN_TEAM}=${team}` : ''}`;
  }

  public getListUrl(team: TeamKey): string {
    return `${this._teamSites[team]}/${TEAMS[team].listPath}`;
  }

  public getHubListUrl(list: 'sites' | 'emails'): string {
    return `${this._siteUrl}/${list === 'sites' ? SITES_PATH : EMAILS_PATH}`;
  }

  public async getMySites(team: TeamKey): Promise<ISite[]> {
    return this._sitesWith(team, CAN_ADD);
  }

  public async getFormChoices(team: TeamKey, site: string = ''): Promise<IFormChoices> {
    const choices: Map<string, string[]> = new Map();
    try {
      const data = await this._get<{ value: { InternalName: string; Choices?: string[] }[] }>(
        `${this._teamListUrl(team, site)}/fields?$filter=InternalName eq 'Category' or InternalName eq 'Equipment'`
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

  public async sendSupportRequest(team: TeamKey, request: ISupportRequest, savedId?: number): Promise<boolean> {
    // If the request isn't in a list, this email is the only record of it, so it can't be turned off.
    const { sent } = await this._email('New request', { team, site: request.site }, this._address(team, request.site), {
      audience: 'team',
      id: savedId,
      title: request.subject,
      words: { who: request.name },
      quote: { by: request.name, at: this._now(), text: request.description },
      details: {
        ...(request.onBehalfOf
          ? { For: `${request.onBehalfOf.name} (${request.onBehalfOf.email})`, 'Raised by': `${request.name} (${request.email})` }
          : { From: `${request.name} (${request.email})` }),
        Location: request.location,
        Category: isAudioVisual(request.category) ? `${request.category}, ${request.equipment}` : request.category,
        Priority: request.priority,
        Attachments: request.attachments.map(a => a.name).join(', ')
      },
      link: savedId === undefined ? '' : this._requestLink({ team, site: request.site, id: savedId })
    }, { attachments: request.attachments, cc: request.cc, always: savedId === undefined });
    const { onBehalfOf: owner } = request;
    if (owner && savedId !== undefined) {
      const ref: IRequestRef = { team, site: request.site, id: savedId };
      // The request has been sent by now, so don't ask for it to be sent again if only this fails.
      await this._email('Logged for you', ref, owner.email, {
        audience: 'person',
        id: savedId,
        title: request.subject,
        words: { who: request.name, 'first name': owner.name.trim().split(/\s+/)[0] },
        quote: { by: 'Your request', at: this._now(), text: request.description },
        details: { Location: request.location, Priority: request.priority },
        link: this._personLink(ref)
      }, { replyToTeam: true, cc: request.cc.filter(address => address.toLowerCase() !== request.email.toLowerCase()) }).catch(() => undefined);
    }
    return sent;
  }

  public async saveRequest(team: TeamKey, request: ISupportRequest): Promise<ISavedRequest> {
    const { site } = request;
    const { Id: id } = await this._addItem(team, site, {
      Title: request.subject,
      Location: request.location,
      Category: request.category,
      // Only the IT list has this column.
      ...(team === 'it' && { Equipment: request.equipment }),
      Priority: request.priority,
      Description: request.description,
      ...(request.cc.length && { Cc: request.cc.join(';') }),
      ...(request.onBehalfOf && { OnBehalfOf: JSON.stringify(request.onBehalfOf), RaisedBy: request.name })
    });

    const ref: IRequestRef = { team, site, id };
    const attachmentsSaved: boolean = await this._uploadAttachments(ref, request.attachments);
    if (request.onBehalfOf) {
      // Last, because the user can't change it once it belongs to someone else. SharePoint may not let them do this. Then the
      // Helpdesk does it, as soon as the team opens its queue.
      await this._linkToPerson(ref, request.onBehalfOf).catch(() => undefined);
    }
    return { id, attachmentsSaved };
  }

  public async getMyRequests(team: TeamKey): Promise<ITrackedRequest[]> {
    const sites: ISite[] = await this._sitesWith(team, CAN_VIEW);
    const lists: ITrackedRequest[][] = await Promise.all(sites.map(site => this._getMyRequestsAt(team, site.key)));
    return lists.reduce((all, list) => all.concat(list), []);
  }

  private async _getMyRequestsAt(team: TeamKey, site: string): Promise<ITrackedRequest[]> {
    // User IDs differ between sites, so look it up on the team's own site.
    const me = await this._getMyId(this._teamSites[team]);
    const load = (extra: string): Promise<{ value: Record<string, string | number | null>[] }> => this._get(
      `${this._teamListUrl(team, site)}/items` +
      `?$select=Id,Title,Status,Created,Modified,EditorId,Location,Category,Description${team === 'it' ? ',Equipment' : ''}${extra}` +
      `&$filter=AuthorId eq ${me}&$orderby=Id desc&$top=500`
    );
    // The installers add these columns, so they might not be there yet.
    const data = await load(',NewForUser,Cc,OnBehalfOf,RaisedBy').catch(() => load(',NewForUser')).catch(() => load(''));
    const text = (value: string | number | null): string => value ? String(value) : '';
    // One that this user raised for someone else is only theirs until the Helpdesk has handed it over.
    const isMine = (item: Record<string, string | number | null>): boolean => {
      const owner: IPerson | undefined = parsePerson(text(item.OnBehalfOf));
      return !owner || owner.key.toLowerCase() === (this._context.pageContext.user?.loginName || '').toLowerCase();
    };
    return data.value.filter(isMine).map(item => ({
      team,
      site,
      id: Number(item.Id),
      subject: text(item.Title),
      status: text(item.Status) || 'New',
      created: text(item.Created),
      modified: text(item.Modified),
      location: text(item.Location),
      category: text(item.Category),
      equipment: text(item.Equipment),
      description: text(item.Description),
      cc: readCc(item.Cc),
      raisedBy: text(item.RaisedBy),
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
    const url: string = this._itemUrl(request);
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

  public async setCc(request: ITrackedRequest, cc: string[]): Promise<void> {
    await this._merge(this._itemUrl(request), { Cc: cc.join(';') });
  }

  public async searchPeople(text: string): Promise<IPerson[]> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.post(
      `${this._siteUrl}/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.ClientPeoplePickerSearchUser`,
      SPHttpClient.configurations.v1,
      { body: JSON.stringify({ queryParams: {
        QueryString: text, MaximumEntitySuggestions: 8, PrincipalType: 1, PrincipalSource: 15,
        AllowEmailAddresses: false, AllowOnlyEmailAddresses: false, AllUrlZones: false, SharePointGroupID: 0
      } }) }
    );
    const data = await this._read<{ value: string }>(response);
    const found: { Key: string; DisplayText: string; EntityData?: { Email?: string } }[] = JSON.parse(data.value);
    return found.map(p => ({ name: p.DisplayText, email: p.EntityData?.Email || signInAddress(p.Key), key: p.Key })).filter(p => !!p.email);
  }

  public async clearNew(request: ITrackedRequest): Promise<void> {
    await this._merge(this._itemUrl(request), { NewForUser: '' });
  }

  public async closeRequest(request: ITrackedRequest, reason: string): Promise<void> {
    const url: string = this._itemUrl(request);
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

  public async emailUpdate(request: ITrackedRequest, text: string, closed: boolean = false): Promise<void> {
    const who: string = this._userName();
    await this._email(closed ? 'Person closed it' : 'Person replied', request, this._address(request.team, request.site), {
      audience: 'team',
      id: request.id,
      title: request.subject,
      words: { who },
      quote: { by: who, at: this._now(), text },
      details: { Status: closed ? RESOLVED : request.status, Location: request.location },
      link: this._requestLink(request)
    }, { cc: request.cc });
  }

  /** Returns false if any of them couldn't be added. */
  protected async _uploadAttachments(ref: IRequestRef, attachments: IAttachment[]): Promise<boolean> {
    // One at a time: SharePoint rejects parallel uploads to the same item.
    const names: string[] = attachmentNames(attachments.map(a => a.name));
    let saved: boolean = true;
    for (let i: number = 0; i < names.length; i++) {
      try {
        const response: SPHttpClientResponse = await this._context.spHttpClient.post(
          `${this._itemUrl(ref)}/AttachmentFiles/add(FileName='${encodeURIComponent(names[i])}')`,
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

  /** Hubs set up by an earlier version don't have this list yet. Any other problem must not look like having one site. */
  private async _getSiteRows(): Promise<ISiteRow[]> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.get(
      `${this._listByPath(this._siteUrl, SITES_PATH)}/items?$select=Id,Title,SetUpAs,InUse,ITSupportEmail,SiteTeamEmail,SendFrom&$top=200`,
      SPHttpClient.configurations.v1
    );
    return response.status === 404 ? [] : (await this._read<{ value: ISiteRow[] }>(response)).value || [];
  }

  private _getEmailRows(): Promise<IEmailRow[]> {
    if (!this._emails || Date.now() - this._emails.at > SETTINGS_CACHE_MS) {
      const loading: Promise<IEmailRow[]> = this._get<{ value: IEmailRow[] }>(
        `${this._listByPath(this._siteUrl, EMAILS_PATH)}/items?$select=Title,SendIt,EmailSubject,Heading,Message,ButtonText,Footer,LayoutHtml&$top=100`
        // The built-in wording means the email still goes.
      ).then(data => data.value || [], () => []);
      this._emails = { at: Date.now(), loading };
    }
    return this._emails.loading;
  }

  /** The sites whose list for this team gives the user a permission. With one site there is nothing to choose, so it isn't checked. */
  protected async _sitesWith(team: TeamKey, permission: number): Promise<ISite[]> {
    if (this._sites.length === 1) {
      return this._sites;
    }
    const levels: number[] = await Promise.all(this._sites.map(site => this._getAccess(team, site.key)));
    return this._sites.filter((_, index) => (levels[index] & permission) === permission);
  }

  /** The user's permissions on a list: 0 if they can't open it. */
  protected _getAccess(team: TeamKey, site: string): Promise<number> {
    const url: string = this._teamListUrl(team, site);
    const known = this._access[url];
    if (known && Date.now() - known.at < ACCESS_CACHE_MS) {
      return known.low;
    }
    const low: Promise<number> = this._get<{ EffectiveBasePermissions: { Low: string } }>(`${url}?$select=EffectiveBasePermissions`)
      .then(list => Number(list.EffectiveBasePermissions.Low), (error: Error) => {
        // Only these two mean no access. A dropped connection, or a sign-in that has run out, doesn't.
        if (!known && /returned (403|404)\b/.test(error.message)) {
          return 0;
        }
        if (known) {
          // Carry on with the last answer. SharePoint still checks every list and request itself.
          return known.low;
        }
        throw error;
      });
    this._access[url] = { at: Date.now(), low };
    low.catch(() => { if (this._access[url]?.low === low) { delete this._access[url]; } });
    return low;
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
    const url: string = this._itemUrl(request);
    const [data, item] = await Promise.all([
      this._get<{ value: IItemVersion[] }>(`${url}/versions?$top=500`),
      this._get<{ Created: string; Modified: string }>(`${url}?$select=Created,Modified`)
    ]);
    return correctVersionDates(data.value.sort((a, b) => b.VersionId - a.VersionId), item);
  }

  /** Makes the person the creator of the request, so that they can see it and reply to it in the panel. */
  protected async _linkToPerson(ref: IRequestRef, person: IPerson): Promise<void> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.post(
      `${this._itemUrl(ref)}/ValidateUpdateListItem`,
      SPHttpClient.configurations.v1,
      { body: JSON.stringify({
        // Together, because someone who isn't staff can't change it any more once it has a new owner.
        formValues: [{ FieldName: 'Author', FieldValue: JSON.stringify([{ Key: person.key }]) }, { FieldName: 'OnBehalfOf', FieldValue: '' }],
        bNewDocumentUpdate: true
      }) }
    );
    const result = await this._read<{ value: { HasException: boolean }[] }>(response);
    if (result.value.some(field => field.HasException)) {
      throw new Error('SharePoint did not accept the person.');
    }
  }

  protected async _merge(url: string, fields: Record<string, unknown>): Promise<void> {
    this._check(await this._context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
      body: JSON.stringify(fields)
    }));
  }

  /**
   * Sends one of the emails in the Support Hub Emails list. With asTeam it comes from the team's own address, if the site is
   * set to do that and Exchange lets this user. Otherwise it comes from the user, with answers going to the team.
   */
  protected async _email(
    key: EmailKey, where: { team: TeamKey; site: string }, to: string, content: Omit<IEmailContent, 'tag'>,
    { attachments = [], cc = [], asTeam = false, replyToTeam = asTeam, always = false }: {
      attachments?: IAttachment[]; cc?: string[]; asTeam?: boolean; replyToTeam?: boolean; always?: boolean;
    } = {}
  ): Promise<{ sent: boolean; note?: string }> {
    const rows: IEmailRow[] = await this._getEmailRows();
    if (!always && !isTurnedOn(key, rows)) {
      return { sent: false };
    }
    if (!to) {
      throw new Error('SharePoint has no email address for them.');
    }
    const site: ISite = this._site(where.site);
    const place: string = siteName({ sites: this._sites }, site.key);
    const team: string = this._teams[where.team].name;
    const logo: IEmailLogo | undefined = await this._getLogo();
    const vars = createHubTheme(this._brand.accent, false).vars as Record<string, string>;
    const { subject, html } = buildEmail(key, rows, {
      ...content,
      tag: `[${team}${place && ` ${place}`}${content.id === undefined ? '' : ` #${content.id}`}]`,
      details: { ...(place && { Site: place }), ...content.details },
      words: { team, site: place, status: content.details?.Status || '', location: content.details?.Location || '', ...content.words }
    }, { organisation: this._brand.organisation, colour: vars['--hub-accent'], textColour: vars['--hub-on-accent'], logo });

    // Nobody should get it twice, and the team doesn't need a copy of what it sends.
    const others: string[] = cc.filter(address => [to, this._address(where.team, site.key)].every(known => known.toLowerCase() !== address.toLowerCase()));
    const message: Record<string, unknown> = {
      subject,
      body: { contentType: 'HTML', content: html },
      toRecipients: [{ emailAddress: { address: to } }],
      ...(others.length && { ccRecipients: others.map(address => ({ emailAddress: { address } })) }),
      attachments: attachments.map(a => ({
        '@odata.type': '#microsoft.graph.fileAttachment', name: a.name, contentType: a.contentType, contentBytes: a.content
      } as Record<string, unknown>)).concat(logo && html.indexOf(`cid:${LOGO_ID}`) !== -1 ? [{
        '@odata.type': '#microsoft.graph.fileAttachment', name: 'logo.png', contentType: 'image/png', contentBytes: logo.content,
        contentId: LOGO_ID, isInline: true
      }] : [])
    };
    const teamAddress: string = replyToTeam ? this._address(where.team, site.key) : '';
    let note: string | undefined;
    if (asTeam && teamAddress && site.sendFromTeam) {
      try {
        await this._post({ ...message, from: { emailAddress: { address: teamAddress } } });
        return { sent: true };
      } catch (error) {
        // Only when it was refused. After anything else, such as a dropped connection, it may have been sent.
        if (!wasRefused(error)) {
          throw new Error(explainMailError(error));
        }
        note = `It came from your own address, because your account isn’t allowed to send as ${teamAddress} yet.`;
      }
    }
    try {
      await this._post({ ...message, ...(teamAddress && { replyTo: [{ emailAddress: { address: teamAddress } }] }) });
    } catch (error) {
      throw new Error(explainMailError(error));
    }
    return { sent: true, note };
  }

  private async _post(message: Record<string, unknown>): Promise<void> {
    const client = await this._context.msGraphClientFactory.getClient('3');
    await client.api('/me/sendMail').post({ message, saveToSentItems: true });
  }

  private _getLogo(): Promise<IEmailLogo | undefined> {
    const url: string = this._brand.logoUrl;
    if (this._logo?.url !== url) {
      this._logo = { url, loading: loadLogo(url) };
    }
    return this._logo!.loading;
  }

  protected _userName(): string {
    return this._context.pageContext.user?.displayName || 'Someone';
  }

  protected _now(): string {
    return new Date().toLocaleString(undefined, { day: 'numeric', month: 'long', hour: '2-digit', minute: '2-digit' });
  }

  protected _site(key: string): ISite {
    return this._sites.filter(site => site.key === key)[0] || { ...ONLY_SITE, key };
  }

  protected _address(team: TeamKey, site: string): string {
    return this._site(site).teamEmails[team];
  }

  /** Only sites in this tenant are used; anything else falls back to the Support Hub site. */
  protected _teamSite(value: string | undefined): string {
    const url: string = httpsUrl(value || '', this._siteUrl).replace(/\/+$/, '');
    return url && new URL(url).origin === new URL(this._siteUrl).origin ? url : this._siteUrl;
  }

  /** For the team. */
  protected _requestLink({ team, site, id }: IRequestRef): string {
    return this._helpdeskUrl
      ? `${this._helpdeskUrl}?team=${team}${site && `&site=${site}`}&request=${id}`
      : `${this._teamSites[team]}/${this._listPath(team, site)}/DispForm.aspx?ID=${id}`;
  }

  /** For the person who sent it: the Support Hub site, where the side panel opens at their request. */
  protected _personLink(request: IRequestRef): string {
    return this.getPanelUrl({ request: requestKey(request) });
  }

  protected _itemUrl({ team, site, id }: IRequestRef): string {
    return `${this._teamListUrl(team, site)}/items(${id})`;
  }

  protected _listPath(team: TeamKey, site: string): string {
    return `${TEAMS[team].listPath}${site && `-${site}`}`;
  }

  protected _teamListUrl(team: TeamKey, site: string): string {
    return site ? this._listByPath(this._teamSites[team], this._listPath(team, site)) : this._listUrl(this._teamSites[team], TEAMS[team].listTitle);
  }

  /** By address, which stays the same if someone renames the list. */
  protected _listByPath(siteUrl: string, path: string): string {
    return `${siteUrl}/_api/web/GetList('${`${new URL(siteUrl).pathname.replace(/\/$/, '')}/${path}`}')`;
  }

  protected _listUrl(siteUrl: string, title: string): string {
    return `${siteUrl}/_api/web/lists/getByTitle('${encodeURIComponent(title)}')`;
  }

  protected async _get<T>(url: string): Promise<T> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    return this._read<T>(response);
  }

  protected async _addItem(team: TeamKey, site: string, fields: Record<string, unknown>): Promise<{ Id: number }> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.post(
      `${this._teamListUrl(team, site)}/items`,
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
    if (!response.ok) {
      // SharePoint usually says what was wrong, such as which column is missing.
      const details = await response.json().catch(() => undefined);
      const error = details?.['odata.error'] || details?.error;
      const message: string = error?.message?.value || (typeof error?.message === 'string' ? error.message : '');
      throw new Error(`SharePoint returned ${response.status} ${response.statusText}${message && `: ${message}`}`);
    }
    return response.json();
  }
}
