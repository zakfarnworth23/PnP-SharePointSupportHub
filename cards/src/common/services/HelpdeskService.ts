import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import type { IAttachment } from './attachments';
import { readArticles, type IArticleLink } from './IKnowledgeService';
import {
  explainLoadError, isAudioVisual, RESOLVED, TEAMS, type IPerson, type IRequestRef, type ISite, type ISupportHubService, type ISupportRequest, type ITeam, type ITrackedRequest,
  type TeamKey
} from './ISupportHubService';
import { typicalTime, type ITypicalTime } from './serviceStatus';
import { byReporter, parsePerson, readCc, readEntry, signInAddress, SupportHubService, type IItemVersion } from './SupportHubService';

export type { IPerson } from './ISupportHubService';

export interface IStaffMember {
  id: number;
  name: string;
  email: string;
}

export interface IDeskRequest extends ITrackedRequest {
  priority: string;
  reporter: IPerson;
  assignedTo?: { id: number; name: string };
  /** Knowledge Base articles that have been sent to them. */
  articles: IArticleLink[];
  /** Nobody in the team has answered yet, and the list has somewhere to say when they do. */
  unanswered: boolean;
  /** The person has replied and nobody has dealt with it yet. */
  newReply: boolean;
}

export interface IDeskQueue {
  requests: IDeskRequest[];
  /** The keys of the sites that couldn't be loaded. */
  failedSites: string[];
  /** Why, if there are any. */
  problem?: string;
}

export interface IThreadEntry {
  id: string;
  kind: 'reply' | 'note' | 'change';
  author: string;
  text: string;
  created: string;
  fromReporter: boolean;
  byEmail?: boolean;
}

export interface IFileLink {
  name: string;
  url: string;
}

export interface IDeskChanges {
  reply?: string;
  status?: string;
  priority?: string;
  category?: string;
  equipment?: string;
  /** Sends the email only to the person who sent the request, and not to anyone copied in. */
  onlyReporter?: boolean;
  /** Null for nobody. */
  assignedTo?: IStaffMember | null; // eslint-disable-line @rushstack/no-new-null
}

export interface IReport {
  months: { label: string; opened: number; resolved: number }[];
  categories: { name: string; count: number }[];
  /** Undefined if nothing was resolved. */
  averageHours: number | undefined;
}

export interface IReportItem {
  Created: string;
  Modified: string;
  Status?: string;
  Category?: string;
  ResolvedDate?: string;
}

export interface IHelpdeskService extends ISupportHubService {
  /** The teams whose requests this user may manage. SharePoint decides, from the permissions on each list. */
  getMyTeams(): Promise<TeamKey[]>;
  /** The Helpdesk's own page. */
  getHelpdeskUrl(): string;
  /** The sites whose requests to a team this user may manage. */
  getDeskSites(team: TeamKey): Promise<ISite[]>;
  /** From all of the user's sites together. If some of them can't be loaded, the rest still are. */
  getQueue(team: TeamKey, resolved: boolean): Promise<IDeskQueue>;
  getThread(request: IDeskRequest): Promise<{ entries: IThreadEntry[]; files: IFileLink[] }>;
  getStaff(team: TeamKey, site: string): Promise<IStaffMember[]>;
  getStatuses(team: TeamKey, site: string): Promise<string[]>;
  /** Saves everything together. Returns a message if there was anything wrong with the emails about it. */
  applyChanges(request: IDeskRequest, changes: IDeskChanges, attachments?: IAttachment[]): Promise<string | undefined>;
  /** Keeps articles with the request, as well as any it already has. */
  linkArticles(request: IDeskRequest, articles: IArticleLink[]): Promise<void>;
  markRead(request: IDeskRequest): Promise<void>;
  addNote(request: IDeskRequest, text: string): Promise<void>;
  /** Emails people mentioned with @ in a reply or note. Returns a message if there was anything wrong. */
  emailMentions(request: IDeskRequest, text: string, people: IStaffMember[], isNote: boolean): Promise<string | undefined>;
  /** Moves a request to the other team at the same site, and returns its new number. */
  passOn(request: IDeskRequest, to: TeamKey): Promise<number>;
  logRequest(team: TeamKey, person: IPerson, request: ISupportRequest): Promise<number>;
  /** For one site, or all of the user's. */
  getReport(team: TeamKey, site?: string): Promise<IReport>;
  /** How soon a team has been answering lately. Nothing without enough requests, or if this user can't see all the sites. */
  getTypicalTime(team: TeamKey): Promise<ITypicalTime | undefined>;
}

interface IDeskItem {
  Id: number;
  Title?: string;
  Status?: string;
  Created: string;
  Modified: string;
  Location?: string;
  Category?: string;
  Equipment?: string;
  Description?: string;
  Priority?: string;
  NewReply?: string;
  OnBehalfOf?: string;
  Cc?: string;
  RaisedBy?: string;
  Articles?: string;
  FirstReply?: string | null; // eslint-disable-line @rushstack/no-new-null
  Author?: { Title?: string; EMail?: string; Name?: string };
  AssignedTo?: { Id: number; Title: string };
}

/** "Override List Behaviors", which lets staff see requests they didn't send, and editing. */
const CAN_MANAGE: number = 0x100 + 0x4;
/** Recent enough to be fair, and long enough to have plenty of requests. */
const TYPICAL_DAYS: number = 60;
const MONTHS: number = 6;

const firstName = (name: string): string => name.trim().split(/\s+/)[0];
const categoryOf = (request: { category: string; equipment: string }): string =>
  isAudioVisual(request.category) && request.equipment ? `${request.category}, ${request.equipment}` : request.category;

/** Turns the versions of a request, newest first, into the replies and changes made to it, oldest first. */
export function buildThread(versions: IItemVersion[]): IThreadEntry[] {
  const entries: IThreadEntry[] = [];
  versions.slice().reverse().forEach((version, index, oldestFirst) => {
    const previous: IItemVersion | undefined = oldestFirst[index - 1];
    const base = {
      author: version.Editor?.LookupValue || 'Unknown',
      created: version.Created,
      fromReporter: byReporter(version)
    };
    const change = (key: string, text: string): void => {
      entries.push({ ...base, id: `${version.VersionId}-${key}`, kind: 'change', text });
    };
    if (previous && previous.Status !== version.Status) {
      change('status', `${previous.Status || 'New'} to ${version.Status}`);
    }
    const assigned: string = version.AssignedTo?.LookupValue || '';
    if (previous && (previous.AssignedTo?.LookupValue || '') !== assigned) {
      change('assigned', assigned ? `Assigned to ${assigned}` : 'Unassigned');
    }
    if (version.Updates?.trim()) {
      const { author, text, mine, byEmail } = readEntry(version);
      entries.push({ id: String(version.VersionId), kind: 'reply', author, text, created: base.created, fromReporter: mine, byEmail });
    }
  });
  return entries;
}

export function buildReport(items: IReportItem[], now: Date = new Date()): IReport {
  const monthKey = (date: Date): string => `${date.getFullYear()}-${date.getMonth()}`;
  const first: Date = new Date(now.getFullYear(), now.getMonth() - MONTHS + 1, 1);
  const months = Array.from({ length: MONTHS }, (_, i) => {
    const date: Date = new Date(first.getFullYear(), first.getMonth() + i, 1);
    return { key: monthKey(date), label: date.toLocaleDateString(undefined, { month: 'short' }), opened: 0, resolved: 0 };
  });
  const counts: Record<string, number> = {};
  const hours: number[] = [];
  items.forEach(item => {
    const created: Date = new Date(item.Created);
    const openedIn = months.filter(m => m.key === monthKey(created))[0];
    if (openedIn) {
      openedIn.opened++;
      const category: string = item.Category || 'Other';
      counts[category] = (counts[category] || 0) + 1;
    }
    if (item.Status === RESOLVED) {
      // Requests resolved before the Helpdesk was set up have no resolved date.
      const resolved: Date = new Date(item.ResolvedDate || item.Modified);
      const resolvedIn = months.filter(m => m.key === monthKey(resolved))[0];
      if (resolvedIn) {
        resolvedIn.resolved++;
        hours.push((resolved.getTime() - created.getTime()) / 3600000);
      }
    }
  });
  return {
    months: months.map(({ label, opened, resolved }) => ({ label, opened, resolved })),
    categories: Object.keys(counts).map(name => ({ name, count: counts[name] })).sort((a, b) => b.count - a.count),
    averageHours: hours.length ? hours.reduce((sum, h) => sum + h, 0) / hours.length : undefined
  };
}

export class HelpdeskService extends SupportHubService implements IHelpdeskService {

  public getHelpdeskUrl(): string {
    return this._helpdeskUrl || `${this._siteUrl}/SitePages/Helpdesk.aspx`;
  }

  public async getMyTeams(): Promise<TeamKey[]> {
    const teams: TeamKey[] = ['it', 'siteTeam'];
    const sites: ISite[][] = await Promise.all(teams.map(team => this.getDeskSites(team).catch(() => [])));
    return teams.filter((_, index) => sites[index].length > 0);
  }

  public async getDeskSites(team: TeamKey): Promise<ISite[]> {
    const levels: number[] = await Promise.all(this._sites.map(site => this._getAccess(team, site.key)));
    return this._sites.filter((_, index) => (levels[index] & CAN_MANAGE) === CAN_MANAGE);
  }

  public async getQueue(team: TeamKey, resolved: boolean): Promise<IDeskQueue> {
    const sites: ISite[] = await this.getDeskSites(team);
    const problems: string[] = [];
    const failedSites: string[] = [];
    const queues: IDeskRequest[][] = await Promise.all(sites.map(site => this._getQueueAt(team, site.key, resolved)
      // Lists that the installer hasn't updated yet don't have the newest columns.
      .catch(error => /returned 400\b/.test((error as Error).message) ? this._getQueueAt(team, site.key, resolved, true) : Promise.reject(error))
      .catch(error => {
        failedSites.push(site.key);
        problems.push(`${sites.length > 1 ? `${site.name}: ` : ''}${explainLoadError(error)}`);
        return [];
      })));
    return { requests: queues.reduce((all, queue) => all.concat(queue), []), failedSites, problem: problems.join(' ') || undefined };
  }

  private async _getQueueAt(team: TeamKey, site: string, resolved: boolean, older: boolean = false): Promise<IDeskRequest[]> {
    const equipment: string = team === 'it' ? ',Equipment' : '';
    const data = await this._get<{ value: IDeskItem[] }>(
      `${this._teamListUrl(team, site)}/items?$select=Id,Title,Status,Created,Modified,Location,Category,Description,Priority,NewReply,OnBehalfOf${older ? '' : ',Cc,RaisedBy,Articles,FirstReply'}` +
      `${equipment},Author/Title,Author/EMail,Author/Name,AssignedTo/Id,AssignedTo/Title&$expand=Author,AssignedTo` +
      (resolved ? `&$filter=Status eq '${RESOLVED}'&$orderby=Id desc&$top=300` : `&$filter=Status ne '${RESOLVED}'&$orderby=Id desc&$top=1000`)
    );
    return Promise.all(data.value.map(async item => {
      const person: IPerson | undefined = parsePerson(item.OnBehalfOf);
      if (person) {
        await this._linkToPerson({ team, site, id: item.Id }, person).catch(() => undefined);
      }
      return {
        team,
        site,
        id: item.Id,
        subject: item.Title || '',
        status: item.Status || 'New',
        created: item.Created,
        modified: item.Modified,
        location: item.Location || '',
        category: item.Category || '',
        equipment: item.Equipment || '',
        description: item.Description || '',
        cc: readCc(item.Cc),
        raisedBy: item.RaisedBy || '',
        articles: readArticles(item.Articles),
        unanswered: !older && !item.FirstReply,
        priority: item.Priority || 'Normal',
        newReply: item.NewReply === 'Yes',
        reporter: person || { name: item.Author?.Title || 'Unknown', email: item.Author?.EMail || signInAddress(item.Author?.Name), key: item.Author?.Name || '' },
        assignedTo: item.AssignedTo ? { id: item.AssignedTo.Id, name: item.AssignedTo.Title } : undefined,
        lastChangedByMe: false
      };
    }));
  }

  public async getThread(request: IDeskRequest): Promise<{ entries: IThreadEntry[]; files: IFileLink[] }> {
    const [versions, notes, files] = await Promise.all([
      this._getVersions(request),
      this._get<{ value: { Id: number; Note?: string; Created: string; Author?: { Title?: string } }[] }>(
        `${this._notesUrl(request)}/items?$select=Id,Note,Created,Author/Title&$expand=Author&$filter=RequestId eq ${request.id}&$top=500`
      ),
      this._getFiles(request)
    ]);
    const entries: IThreadEntry[] = buildThread(versions).concat(notes.value.map(note => ({
      id: `note-${note.Id}`,
      kind: 'note' as const,
      author: note.Author?.Title || 'Unknown',
      text: note.Note || '',
      created: note.Created,
      fromReporter: false
    })));
    entries.sort((a, b) => new Date(a.created).getTime() - new Date(b.created).getTime());
    return { entries, files };
  }

  public async getStaff(team: TeamKey, siteKey: string): Promise<IStaffMember[]> {
    const site: string = `${this._teamSites[team]}/_api/web`;
    const group: string = `${TEAMS[team].staffGroup}${siteKey && ` - ${this._site(siteKey).setUpAs}`}`;
    const [members, me] = await Promise.all([
      this._get<{ value: { Id: number; Title: string; Email?: string; LoginName?: string; PrincipalType: number }[] }>(
        `${site}/sitegroups/getByName('${encodeURIComponent(group)}')/users?$select=Id,Title,Email,LoginName,PrincipalType`
      ).catch(() => ({ value: [] })),
      this._get<{ Id: number; Title: string; Email?: string; LoginName?: string }>(`${site}/currentuser?$select=Id,Title,Email,LoginName`)
    ]);
    // A new tenant can take a day or more to fill in people's email addresses.
    const addressOf = (user: { Email?: string; LoginName?: string }): string => user.Email || signInAddress(user.LoginName);
    const staff: IStaffMember[] = members.value.filter(u => u.PrincipalType === 1).map(u => ({ id: u.Id, name: u.Title, email: addressOf(u) }));
    if (!staff.some(person => person.id === me.Id)) {
      staff.push({ id: me.Id, name: me.Title, email: addressOf(me) });
    }
    return staff.sort((a, b) => a.name.localeCompare(b.name));
  }

  public async getStatuses(team: TeamKey, site: string): Promise<string[]> {
    const field = await this._get<{ Choices?: string[] }>(`${this._teamListUrl(team, site)}/fields/getByInternalNameOrTitle('Status')`);
    return field.Choices || [];
  }

  public async linkArticles(request: IDeskRequest, articles: IArticleLink[]): Promise<void> {
    const all: IArticleLink[] = request.articles.concat(articles.filter(link => !request.articles.some(known => known.url === link.url)));
    if (all.length > request.articles.length) {
      await this._merge(this._itemUrl(request), { Articles: JSON.stringify(all.map(({ title, url }) => ({ title, url }))) });
    }
  }

  public async applyChanges(request: IDeskRequest, changes: IDeskChanges, attachments: IAttachment[] = []): Promise<string | undefined> {
    const filesSaved: boolean = await this._uploadAttachments(request, attachments);
    if (!filesSaved) {
      throw new Error('An attachment could not be saved.');
    }
    const url: string = this._itemUrl(request);
    const statusChanged: boolean = changes.status !== undefined && changes.status !== request.status;
    const tellReporter: boolean = !!changes.reply || statusChanged;

    const fields: Record<string, unknown> = { NewReply: '' };
    if (changes.reply) { fields.Updates = changes.reply; }
    if (changes.status !== undefined) { fields.Status = changes.status; }
    if (changes.priority !== undefined) { fields.Priority = changes.priority; }
    if (changes.category !== undefined) { fields.Category = changes.category; }
    if (changes.equipment !== undefined && request.team === 'it') { fields.Equipment = changes.equipment; }
    if (changes.assignedTo !== undefined) { fields.AssignedToId = changes.assignedTo ? changes.assignedTo.id : null; }
    if (statusChanged) { fields.ResolvedDate = changes.status === RESOLVED ? new Date().toISOString() : null; }

    if (request.unanswered && (changes.reply || changes.status === RESOLVED)) { fields.FirstReply = new Date().toISOString(); }

    let version: number = 0;
    if (tellReporter) {
      // The email is sent from here straight away, so tell the flow that this version has been dealt with.
      version = await this._getVersionId(url);
      fields.NotifiedVersion = String(version + 512);
      fields.NewForUser = 'Yes';
    }
    await this._merge(url, fields);

    let problem: string | undefined;
    let note: string | undefined;
    if (tellReporter) {
      try {
        note = await this._emailReporter(request, changes, statusChanged, attachments);
      } catch (error) {
        problem = (error as Error).message;
        // Hand it back to the flow, if it has been set up, to try instead.
        await this._merge(url, { NotifiedVersion: String(version) }).catch(() => undefined);
      }
    }
    if (changes.assignedTo && changes.assignedTo.id !== request.assignedTo?.id) {
      try {
        note = await this._emailAssignee(request, changes.assignedTo) || note;
      } catch (error) {
        problem = problem || (error as Error).message;
      }
    }
    return problem ? `That was saved, but an email about it couldn’t be sent. ${problem}` : note && `The email was sent. ${note}`;
  }

  public async markRead(request: IDeskRequest): Promise<void> {
    await this._merge(this._itemUrl(request), { NewReply: '' });
  }

  public async addNote(request: IDeskRequest, text: string): Promise<void> {
    this._check(await this._context.spHttpClient.post(`${this._notesUrl(request)}/items`, SPHttpClient.configurations.v1, {
      body: JSON.stringify({ Title: `#${request.id}`, RequestId: request.id, Note: text })
    }));
  }

  public async emailMentions(request: IDeskRequest, text: string, people: IStaffMember[], isNote: boolean): Promise<string | undefined> {
    const who: string = this._userName();
    const results: { problem?: string; note?: string }[] = await Promise.all(people.map(person => this._email('You were mentioned', request, person.email, {
      audience: 'staff',
      id: request.id,
      title: request.subject,
      words: { who, 'first name': firstName(person.name) },
      quote: { by: who, at: `${isNote ? 'Internal note' : `Reply to ${request.reporter.name}`}, ${this._now()}`, text },
      link: this._requestLink(request)
    }, { asTeam: true }).then(({ note }) => ({ note }), error => ({ problem: `${person.name}: ${(error as Error).message}` }))));
    const problems: string = results.map(result => result.problem).filter(Boolean).join(' ');
    const note: string | undefined = results.map(result => result.note).filter(Boolean)[0];
    return problems ? `That was saved, but someone you mentioned couldn’t be emailed. ${problems}` : note && `The email was sent. ${note}`;
  }

  public async passOn(request: IDeskRequest, to: TeamKey): Promise<number> {
    const { entries, files } = await this.getThread(request);
    const from: ITeam = this._teams[request.team];
    // Notes stay behind: they are private to the first team.
    const replies: string[] = entries.filter(e => e.kind === 'reply').map(e => `${e.author}: ${e.text}`);
    const description: string = [request.description, '', `Passed on from ${from.name} #${request.id}.`].concat(replies).join('\n');
    const attachments: IAttachment[] = await Promise.all(files.map(file => this._download(file)));

    const { Id: id } = await this._addItem(to, request.site, {
      Title: request.subject,
      Location: request.location,
      Category: 'Other',
      Priority: request.priority,
      Description: description,
      // This team can't change the other team's list, so they link it to the person when they open it.
      OnBehalfOf: JSON.stringify(request.reporter),
      ...(request.raisedBy && { RaisedBy: request.raisedBy }),
      ...(request.cc.length && { Cc: request.cc.join(';') })
    });
    const passed: IRequestRef = { team: to, site: request.site, id };
    await this._uploadAttachments(passed, attachments);
    await this.applyChanges(request, {
      status: RESOLVED,
      reply: `I’ve passed this to ${this._teams[to].sentenceName}. It is now ${this._teams[to].name} #${id}.`
    });
    await this._email('New request', passed, this._address(to, request.site), {
      audience: 'team',
      id,
      title: request.subject,
      words: { who: request.reporter.name },
      quote: { by: request.reporter.name, at: this._now(), text: description },
      details: this._details(request),
      link: this._requestLink(passed)
    }).catch(() => undefined);
    return id;
  }

  public async logRequest(team: TeamKey, person: IPerson, request: ISupportRequest): Promise<number> {
    const { site } = request;
    const { Id: id } = await this._addItem(team, site, {
      Title: request.subject,
      Location: request.location,
      Category: request.category,
      ...(team === 'it' && { Equipment: request.equipment }),
      Priority: request.priority,
      Description: request.description,
      OnBehalfOf: JSON.stringify(person),
      RaisedBy: this._userName(),
      ...(request.cc.length && { Cc: request.cc.join(';') })
    });
    const ref: IRequestRef = { team, site, id };
    await this._uploadAttachments(ref, request.attachments);
    await this._linkToPerson(ref, person).catch(() => undefined);
    await this._email('Logged for you', ref, person.email, {
      audience: 'person',
      id,
      title: request.subject,
      words: { who: this._userName(), 'first name': firstName(person.name) },
      quote: { by: 'Your request', at: this._now(), text: request.description },
      details: { Location: request.location, Category: categoryOf(request), Priority: request.priority },
      link: this._personLink(ref)
    }, { asTeam: true, cc: request.cc }).catch(() => undefined);
    return id;
  }

  public async getTypicalTime(team: TeamKey): Promise<ITypicalTime | undefined> {
    const sites: ISite[] = await this.getDeskSites(team);
    if (sites.length < this._sites.length) {
      return undefined;
    }
    const since: string = new Date(Date.now() - TYPICAL_DAYS * 24 * 60 * 60 * 1000).toISOString();
    const lists: { value: { Created: string; FirstReply?: string }[] }[] = await Promise.all(sites.map(s => this._get<{ value: { Created: string; FirstReply?: string }[] }>(
      `${this._teamListUrl(team, s.key)}/items?$select=Created,FirstReply&$filter=Created ge datetime'${since}'&$orderby=Id desc&$top=2000`)));
    return typicalTime(lists.reduce<{ created: string; answered: string }[]>((all, { value }) =>
      all.concat(value.filter(item => item.FirstReply).map(item => ({ created: item.Created, answered: item.FirstReply! }))), []));
  }

  public async getReport(team: TeamKey, site?: string): Promise<IReport> {
    const now: Date = new Date();
    const since: string = new Date(now.getFullYear(), now.getMonth() - MONTHS + 1, 1).toISOString();
    const sites: ISite[] = (await this.getDeskSites(team)).filter(s => site === undefined || s.key === site);
    const lists: { value: IReportItem[] }[] = await Promise.all(sites.map(s => this._get<{ value: IReportItem[] }>(
      `${this._teamListUrl(team, s.key)}/items?$select=Created,Modified,Status,Category,ResolvedDate` +
      `&$filter=Modified ge datetime'${since}'&$orderby=Id desc&$top=5000`
    )));
    return buildReport(lists.reduce<IReportItem[]>((all, list) => all.concat(list.value), []), now);
  }

  private _notesUrl({ team, site }: IRequestRef): string {
    return site
      ? this._listByPath(this._teamSites[team], `${TEAMS[team].notesPath}-${site}`)
      : this._listUrl(this._teamSites[team], TEAMS[team].notesTitle);
  }

  private async _getFiles(request: IDeskRequest): Promise<IFileLink[]> {
    const data = await this._get<{ value: { FileName: string; ServerRelativeUrl: string }[] }>(
      `${this._itemUrl(request)}/AttachmentFiles?$select=FileName,ServerRelativeUrl`
    );
    return data.value.map(file => ({
      name: file.FileName,
      url: new URL(file.ServerRelativeUrl.split('/').map(encodeURIComponent).join('/'), this._siteUrl).href
    }));
  }

  private async _download(file: IFileLink): Promise<IAttachment> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.get(file.url, SPHttpClient.configurations.v1);
    this._check(response);
    const bytes: Uint8Array = new Uint8Array(await response.arrayBuffer());
    let binary: string = '';
    bytes.forEach(byte => { binary += String.fromCharCode(byte); });
    return { name: file.name, contentType: 'application/octet-stream', size: bytes.length, content: btoa(binary) };
  }

  private async _emailReporter(request: IDeskRequest, changes: IDeskChanges, statusChanged: boolean, attachments: IAttachment[]): Promise<string | undefined> {
    const status: string = changes.status || request.status;
    const who: string = this._userName();
    const { note } = await this._email(statusChanged && status === RESOLVED ? 'Resolved' : changes.reply ? 'Team replied' : 'Status changed',
      request, request.reporter.email, {
        audience: 'person',
        id: request.id,
        title: request.subject,
        words: { who, 'first name': firstName(request.reporter.name) },
        quote: changes.reply ? { by: who, at: this._now(), text: changes.reply } : undefined,
        details: { Status: status },
        link: this._personLink(request)
      }, { asTeam: true, attachments, cc: changes.onlyReporter ? [] : request.cc });
    return note;
  }

  private async _emailAssignee(request: IDeskRequest, person: IStaffMember): Promise<string | undefined> {
    const { note } = await this._email('Assigned to you', request, person.email, {
      audience: 'staff',
      id: request.id,
      title: request.subject,
      words: { who: this._userName(), 'first name': firstName(person.name) },
      quote: { by: request.reporter.name, at: '', text: request.description },
      details: this._details(request),
      link: this._requestLink(request)
    }, { asTeam: true });
    return note;
  }

  private _details(request: IDeskRequest): Record<string, string> {
    return {
      From: `${request.reporter.name} (${request.reporter.email})`,
      Location: request.location,
      Category: categoryOf(request),
      Priority: request.priority
    };
  }
}
