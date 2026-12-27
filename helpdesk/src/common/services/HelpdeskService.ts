import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import type { IAttachment } from './attachments';
import {
  RESOLVED, TEAMS, type ISupportHubService, type ISupportRequest, type ITeam, type ITrackedRequest, type TeamKey
} from './ISupportHubService';
import { byReporter, readEntry, REPLY_ABOVE, signInAddress, SupportHubService, type IItemVersion } from './SupportHubService';

export interface IPerson {
  name: string;
  email: string;
  /** The person's SharePoint sign-in, such as i:0#.f|membership|alex@contoso.com */
  key: string;
}

export interface IStaffMember {
  id: number;
  name: string;
  email: string;
}

export interface IDeskRequest extends ITrackedRequest {
  priority: string;
  reporter: IPerson;
  assignedTo?: { id: number; name: string };
  /** The person has replied and nobody has dealt with it yet. */
  newReply: boolean;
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
  getQueue(team: TeamKey, resolved: boolean): Promise<IDeskRequest[]>;
  getThread(request: IDeskRequest): Promise<{ entries: IThreadEntry[]; files: IFileLink[] }>;
  getStaff(team: TeamKey): Promise<IStaffMember[]>;
  getStatuses(team: TeamKey): Promise<string[]>;
  /** Saves everything together. Resolves to false if it was saved but an email couldn't be sent. */
  /** Returns why, if it was saved but an email about it couldn't be sent. */
  applyChanges(request: IDeskRequest, changes: IDeskChanges, attachments?: IAttachment[]): Promise<string | undefined>;
  markRead(request: IDeskRequest): Promise<void>;
  addNote(request: IDeskRequest, text: string): Promise<void>;
  /** Emails people mentioned with @ in a reply or note. Resolves to false if any email couldn't be sent. */
  emailMentions(request: IDeskRequest, text: string, people: IStaffMember[], isNote: boolean): Promise<string | undefined>;
  /** Moves a request to the other team and returns its new number. */
  passOn(request: IDeskRequest, to: TeamKey, toEmail: string): Promise<number>;
  logRequest(team: TeamKey, person: IPerson, request: ISupportRequest): Promise<number>;
  searchPeople(text: string): Promise<IPerson[]>;
  getReport(team: TeamKey): Promise<IReport>;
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
  Author?: { Title?: string; EMail?: string; Name?: string };
  AssignedTo?: { Id: number; Title: string };
}

const CAN_MANAGE_ALL: number = 0x100; // "Override List Behaviors", which lets staff see requests they didn't send.
const CAN_EDIT: number = 0x4;
const MONTHS: number = 6;

/** Who a request is really from, when a member of staff put it in the list. */
export function parsePerson(value: string | undefined): IPerson | undefined {
  try {
    const person: IPerson = JSON.parse(value || '');
    return person.name && person.email && person.key ? { name: person.name, email: person.email, key: person.key } : undefined;
  } catch {
    return undefined;
  }
}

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
      change('assigned', assigned ? `Assigned to ${assigned}` : 'Assigned to nobody');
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

  public async getMyTeams(): Promise<TeamKey[]> {
    const teams: TeamKey[] = ['it', 'siteTeam'];
    const allowed: boolean[] = await Promise.all(teams.map(async team => {
      try {
        const list = await this._get<{ EffectiveBasePermissions: { Low: string } }>(`${this._teamListUrl(team)}?$select=EffectiveBasePermissions`);
        const low: number = Number(list.EffectiveBasePermissions.Low);
        return (low & CAN_MANAGE_ALL) !== 0 && (low & CAN_EDIT) !== 0;
      } catch {
        return false;
      }
    }));
    return teams.filter((_, index) => allowed[index]);
  }

  public async getQueue(team: TeamKey, resolved: boolean): Promise<IDeskRequest[]> {
    const equipment: string = team === 'it' ? ',Equipment' : '';
    const data = await this._get<{ value: IDeskItem[] }>(
      `${this._teamListUrl(team)}/items?$select=Id,Title,Status,Created,Modified,Location,Category,Description,Priority,NewReply,OnBehalfOf` +
      `${equipment},Author/Title,Author/EMail,Author/Name,AssignedTo/Id,AssignedTo/Title&$expand=Author,AssignedTo` +
      (resolved ? `&$filter=Status eq '${RESOLVED}'&$orderby=Id desc&$top=300` : `&$filter=Status ne '${RESOLVED}'&$orderby=Id desc&$top=1000`)
    );
    return Promise.all(data.value.map(async item => {
      const person: IPerson | undefined = parsePerson(item.OnBehalfOf);
      if (person) {
        await this._linkToPerson(team, item.Id, person).catch(() => undefined);
      }
      return {
        team,
        id: item.Id,
        subject: item.Title || '',
        status: item.Status || 'New',
        created: item.Created,
        modified: item.Modified,
        location: item.Location || '',
        category: item.Category || '',
        equipment: item.Equipment || '',
        description: item.Description || '',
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
        `${this._notesUrl(request.team)}/items?$select=Id,Note,Created,Author/Title&$expand=Author&$filter=RequestId eq ${request.id}&$top=500`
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

  public async getStaff(team: TeamKey): Promise<IStaffMember[]> {
    const site: string = `${this._teamSites[team]}/_api/web`;
    const [group, me] = await Promise.all([
      this._get<{ value: { Id: number; Title: string; Email?: string; LoginName?: string; PrincipalType: number }[] }>(
        `${site}/sitegroups/getByName('${encodeURIComponent(TEAMS[team].staffGroup)}')/users?$select=Id,Title,Email,LoginName,PrincipalType`
      ).catch(() => ({ value: [] })),
      this._get<{ Id: number; Title: string; Email?: string; LoginName?: string }>(`${site}/currentuser?$select=Id,Title,Email,LoginName`)
    ]);
    // A new tenant can take a day or more to fill in people's email addresses.
    const addressOf = (user: { Email?: string; LoginName?: string }): string => user.Email || signInAddress(user.LoginName);
    const staff: IStaffMember[] = group.value.filter(u => u.PrincipalType === 1).map(u => ({ id: u.Id, name: u.Title, email: addressOf(u) }));
    if (!staff.some(person => person.id === me.Id)) {
      staff.push({ id: me.Id, name: me.Title, email: addressOf(me) });
    }
    return staff.sort((a, b) => a.name.localeCompare(b.name));
  }

  public async getStatuses(team: TeamKey): Promise<string[]> {
    const field = await this._get<{ Choices?: string[] }>(`${this._teamListUrl(team)}/fields/getByInternalNameOrTitle('Status')`);
    return field.Choices || [];
  }

  public async applyChanges(request: IDeskRequest, changes: IDeskChanges, attachments: IAttachment[] = []): Promise<string | undefined> {
    const filesSaved: boolean = await this._uploadAttachments(request.team, request.id, attachments);
    if (!filesSaved) {
      throw new Error('An attachment could not be saved.');
    }
    const url: string = this._itemUrl(request.team, request.id);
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

    let version: number = 0;
    if (tellReporter) {
      // The email is sent from here straight away, so tell the flow that this version has been dealt with.
      version = await this._getVersionId(url);
      fields.NotifiedVersion = String(version + 512);
      fields.NewForUser = 'Yes';
    }
    await this._merge(url, fields);

    let problem: string | undefined;
    if (tellReporter) {
      try {
        await this._emailReporter(request, changes, statusChanged, attachments);
      } catch (error) {
        problem = (error as Error).message;
        // Hand it back to the flow, if it has been set up, to try instead.
        await this._merge(url, { NotifiedVersion: String(version) }).catch(() => undefined);
      }
    }
    if (changes.assignedTo && changes.assignedTo.id !== request.assignedTo?.id) {
      await this._emailAssignee(request, changes.assignedTo).catch(error => { problem = problem || (error as Error).message; });
    }
    return problem;
  }

  public async markRead(request: IDeskRequest): Promise<void> {
    await this._merge(this._itemUrl(request.team, request.id), { NewReply: '' });
  }

  public async addNote(request: IDeskRequest, text: string): Promise<void> {
    this._check(await this._context.spHttpClient.post(`${this._notesUrl(request.team)}/items`, SPHttpClient.configurations.v1, {
      body: JSON.stringify({ Title: `#${request.id}`, RequestId: request.id, Note: text })
    }));
  }

  public async emailMentions(request: IDeskRequest, text: string, people: IStaffMember[], isNote: boolean): Promise<string | undefined> {
    const problems: (string | undefined)[] = await Promise.all(people.map(person => this._sendMail(person.email, {
      subject: this._staffSubject(request, 'You were mentioned'),
      body: {
        contentType: 'Text',
        content: `${isNote ? 'In an internal note' : `In a reply to ${request.reporter.name}`}:\n\n${text}\n\nOpen the request: ${this._requestLink(request.team, request.id)}`
      }
    }).then(() => undefined, error => `${person.name}: ${(error as Error).message}`)));
    return problems.filter(Boolean).join(' ') || undefined;
  }

  public async passOn(request: IDeskRequest, to: TeamKey, toEmail: string): Promise<number> {
    const { entries, files } = await this.getThread(request);
    const from: ITeam = this._teams[request.team];
    // Notes stay behind: they are private to the first team.
    const replies: string[] = entries.filter(e => e.kind === 'reply').map(e => `${e.author}: ${e.text}`);
    const description: string = [request.description, '', `Passed on from ${from.name} #${request.id}.`].concat(replies).join('\n');
    const attachments: IAttachment[] = await Promise.all(files.map(file => this._download(file)));

    const { Id: id } = await this._addItem(to, {
      Title: request.subject,
      Location: request.location,
      Category: 'Other',
      Priority: request.priority,
      Description: description,
      // This team can't change the other team's list, so they link it to the person when they open it.
      OnBehalfOf: JSON.stringify(request.reporter)
    });
    await this._uploadAttachments(to, id, attachments);
    await this.applyChanges(request, {
      status: RESOLVED,
      reply: `I’ve passed this to ${this._teams[to].sentenceName}. It is now ${this._teams[to].name} #${id}.`
    });
    await this._sendMail(toEmail, {
      subject: `[${this._teams[to].name} #${id}] ${request.subject} - ${request.location}`,
      body: { contentType: 'Text', content: `From: ${request.reporter.name} (${request.reporter.email})\n\n${description}\n\nOpen the request: ${this._requestLink(to, id)}` }
    }).catch(() => undefined);
    return id;
  }

  public async logRequest(team: TeamKey, person: IPerson, request: ISupportRequest): Promise<number> {
    const { Id: id } = await this._addItem(team, {
      Title: request.subject,
      Location: request.location,
      Category: request.category,
      ...(team === 'it' && { Equipment: request.equipment }),
      Priority: request.priority,
      Description: request.description,
      OnBehalfOf: JSON.stringify(person)
    });
    await this._uploadAttachments(team, id, request.attachments);
    await this._linkToPerson(team, id, person).catch(() => undefined);
    await this._sendMail(person.email, {
      subject: `[${this._teams[team].name} #${id}] ${request.subject}`,
      body: {
        contentType: 'Text',
        content: `${REPLY_ABOVE}\n\nThis request has been logged for you.\n\n${request.description}\n\nTo reply, answer this email or open the Support tab on any SharePoint page.`
      }
    }, this._teamEmails[team]).catch(() => undefined);
    return id;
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
    return found.filter(p => p.EntityData?.Email).map(p => ({ name: p.DisplayText, email: p.EntityData!.Email!, key: p.Key }));
  }

  public async getReport(team: TeamKey): Promise<IReport> {
    const now: Date = new Date();
    const since: string = new Date(now.getFullYear(), now.getMonth() - MONTHS + 1, 1).toISOString();
    const data = await this._get<{ value: IReportItem[] }>(
      `${this._teamListUrl(team)}/items?$select=Created,Modified,Status,Category,ResolvedDate` +
      `&$filter=Modified ge datetime'${since}'&$orderby=Id desc&$top=5000`
    );
    return buildReport(data.value, now);
  }

  /**
   * For emails between staff. It leaves out the [IT Support #42] that the email replies flow looks for, so that an
   * answer to one can never end up in the conversation that the person who sent the request can see.
   */
  private _staffSubject(request: IDeskRequest, reason: string): string {
    return `${reason}: ${this._teams[request.team].name} request ${request.id}, ${request.subject}`;
  }

  private _notesUrl(team: TeamKey): string {
    return this._listUrl(this._teamSites[team], TEAMS[team].notesTitle);
  }

  private async _getFiles(request: IDeskRequest): Promise<IFileLink[]> {
    const data = await this._get<{ value: { FileName: string; ServerRelativeUrl: string }[] }>(
      `${this._itemUrl(request.team, request.id)}/AttachmentFiles?$select=FileName,ServerRelativeUrl`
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

  /** Makes the person the creator of the request, so that they can see it and reply to it in the panel. */
  private async _linkToPerson(team: TeamKey, id: number, person: IPerson): Promise<void> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.post(
      `${this._itemUrl(team, id)}/ValidateUpdateListItem`,
      SPHttpClient.configurations.v1,
      { body: JSON.stringify({ formValues: [{ FieldName: 'Author', FieldValue: JSON.stringify([{ Key: person.key }]) }], bNewDocumentUpdate: true }) }
    );
    const result = await this._read<{ value: { HasException: boolean }[] }>(response);
    if (result.value.some(field => field.HasException)) {
      throw new Error('SharePoint did not accept the person.');
    }
    await this._merge(this._itemUrl(team, id), { OnBehalfOf: '' });
  }

  private async _emailReporter(request: IDeskRequest, changes: IDeskChanges, statusChanged: boolean, attachments: IAttachment[]): Promise<void> {
    const team: ITeam = this._teams[request.team];
    const lines: string[] = [REPLY_ABOVE, ''];
    if (changes.reply) {
      lines.push(changes.reply, '');
    }
    lines.push(`${statusChanged ? 'The status has changed to' : 'Status'}: ${changes.status || request.status}`, '',
      'To reply, answer this email or open the Support tab on any SharePoint page.');
    await this._sendMail(request.reporter.email, {
      subject: `[${team.name} #${request.id}] ${request.subject}`,
      body: { contentType: 'Text', content: lines.join('\n') },
      attachments: attachments.map(a => ({
        '@odata.type': '#microsoft.graph.fileAttachment', name: a.name, contentType: a.contentType, contentBytes: a.content
      }))
    }, this._teamEmails[request.team]);
  }

  private async _emailAssignee(request: IDeskRequest, person: IStaffMember): Promise<void> {
    await this._sendMail(person.email, {
      subject: this._staffSubject(request, 'Assigned to you'),
      body: {
        contentType: 'Text',
        content: `From: ${request.reporter.name}\nLocation: ${request.location}\nPriority: ${request.priority}\n\n${request.description}\n\n` +
          `Open the request: ${this._requestLink(request.team, request.id)}`
      }
    });
  }
}
