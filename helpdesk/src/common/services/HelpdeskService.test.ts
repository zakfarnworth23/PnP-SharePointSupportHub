jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }), { virtual: true });

import { explainLoadError } from './ISupportHubService';
import { explainMailError } from './SupportHubService';
import { buildReport, buildThread, HelpdeskService, type IDeskRequest } from './HelpdeskService';
import { cleanEmail, parsePerson, readEntry, type IServiceContext } from './SupportHubService';

const SAM = { name: 'Sam Reid', email: 'sam@contoso.com', key: 'i:0#.f|membership|sam@contoso.com' };
const REQUEST: IDeskRequest = {
  team: 'it', site: '', id: 42, subject: 'No picture', status: 'New', created: '2026-01-01T00:00:00Z', modified: '2026-01-01T00:00:00Z',
  location: 'Room 7', category: 'Audio Visual', equipment: 'Projector', description: 'Blank', cc: [], raisedBy: '', articles: [], unanswered: false, lastChangedByMe: false,
  priority: 'High', reporter: SAM, newReply: true
};

interface IAddress { emailAddress: { address: string } }
interface IMail { subject: string; to: string; cc: string[]; from?: string; replyTo?: string; text: string }

/** Answers each address with the first matching entry, and records what was sent. */
const SETTINGS: [string, unknown] = ['Support Hub Settings', { value: [
  { Id: 1, Title: 'ITSupportEmail', SettingValue: 'it@contoso.com' }, { Id: 2, Title: 'SiteTeamEmail', SettingValue: 'site@contoso.com' }
] }];

function setup(answers: [string, unknown][], mailWorks: boolean = true, canSendAs: boolean = true): { service: HelpdeskService; sent: { url: string; body: Record<string, unknown> }[]; mails: IMail[] } {
  const sent: { url: string; body: Record<string, unknown> }[] = [];
  const mails: IMail[] = [];
  const reply = (url: string): unknown => {
    const answer = answers.filter(([part]) => decodeURIComponent(url).indexOf(part) !== -1)[0];
    return { ok: !!answer, status: answer ? 200 : 404, statusText: '', json: async () => answer?.[1] };
  };
  const context = {
    spHttpClient: {
      get: async (url: string) => reply(url),
      post: async (url: string, _: unknown, options: { body: string }) => {
        sent.push({ url: decodeURIComponent(url), body: JSON.parse(options.body) });
        return reply(url);
      }
    },
    msGraphClientFactory: { getClient: async () => ({ api: () => ({ post: async ({ message }: { message: { subject: string; toRecipients: IAddress[]; ccRecipients?: IAddress[]; from?: IAddress; replyTo?: IAddress[]; body: { content: string } } }) => {
      if (!mailWorks) { throw new Error('no'); }
      if (message.from && !canSendAs) { throw Object.assign(new Error('Not allowed'), { statusCode: 403, code: 'ErrorSendAsDenied' }); }
      mails.push({ subject: message.subject, to: message.toRecipients[0].emailAddress.address, cc: (message.ccRecipients || []).map(a => a.emailAddress.address), from: message.from?.emailAddress.address,
        replyTo: message.replyTo?.[0].emailAddress.address, text: message.body.content });
    } }) }) },
    pageContext: { web: { absoluteUrl: 'https://contoso.sharepoint.com/sites/SupportHub' }, user: { displayName: 'Priya Shah' } }
  } as unknown as IServiceContext;
  return { service: new HelpdeskService(context), sent, mails };
}

describe('HelpdeskService', () => {
  it('only offers the teams whose list SharePoint lets the user manage', async () => {
    const full = { EffectiveBasePermissions: { Low: '4294705151' } };
    const contribute = { EffectiveBasePermissions: { Low: '1011028719' } };
    expect(await setup([['IT Support Requests', full], ['Site Team Requests', contribute]]).service.getMyTeams()).toEqual(['it']);
    expect(await setup([['Site Team Requests', full]]).service.getMyTeams()).toEqual(['siteTeam']);
    expect(await setup([]).service.getMyTeams()).toEqual([]);
  });

  it('saves a reply, emails the person and stops the flow sending it again', async () => {
    const { service, sent, mails } = setup([['items(42)', { OData__UIVersionString: '3.0' }]]);
    expect(await service.applyChanges(REQUEST, { reply: 'On our way', status: 'Resolved' })).toBeUndefined();
    expect(sent).toHaveLength(1);
    expect(sent[0].body).toMatchObject({ Updates: 'On our way', Status: 'Resolved', NewReply: '', NewForUser: 'Yes', NotifiedVersion: '2048' });
    expect(sent[0].body.ResolvedDate).toBeTruthy();
    expect(mails).toEqual([expect.objectContaining({ to: 'sam@contoso.com', subject: '[IT Support #42] No picture' })]);
    expect(mails[0].text).toContain('Your request is resolved');
    expect(mails[0].text).toContain('?supportrequest=it-42');
  });

  it('sends an article as a link, and keeps it with the request once', async () => {
    const { service, sent, mails } = setup([['items(42)', { OData__UIVersionString: '3.0' }]]);
    const link = { title: 'Connect <to> Wi-Fi', url: 'https://contoso.sharepoint.com/sites/KnowledgeBase-it/SitePages/Wi-Fi.aspx?a=1&b=2' };
    await service.applyChanges(REQUEST, { reply: `Try this:\n${link.title}: ${link.url}\nOr see https://contoso.com/help.` });
    expect(mails[0].text).toContain('Try this:<br><a href="https://contoso.sharepoint.com/sites/KnowledgeBase-it/SitePages/Wi-Fi.aspx?a=1&amp;b=2"');
    expect(mails[0].text).toContain('>Connect &lt;to&gt; Wi-Fi</a><br>Or see <a href="https://contoso.com/help"');
    await service.linkArticles(REQUEST, [link]);
    expect(JSON.parse(String(sent[1].body.Articles))).toEqual([link]);
    await service.linkArticles({ ...REQUEST, articles: [link] }, [link]);
    expect(sent).toHaveLength(2);
  });

  it('keeps the time of the first answer, but only the first', async () => {
    const { service, sent } = setup([['items(42)', { OData__UIVersionString: '3.0' }]]);
    await service.applyChanges({ ...REQUEST, unanswered: true }, { reply: 'Hello' });
    await service.applyChanges({ ...REQUEST, unanswered: true }, { priority: 'Low' });
    await service.applyChanges({ ...REQUEST, unanswered: false }, { reply: 'Again' });
    expect(sent.map(s => !!s.body.FirstReply)).toEqual([true, false, false]);
  });

  it('hands a reply back to the flow if the email fails', async () => {
    const { service, sent } = setup([['items(42)', { OData__UIVersionString: '3.0' }]], false);
    expect(await service.applyChanges(REQUEST, { reply: 'Hello' })).toContain('no');
    expect(sent[1].body).toEqual({ NotifiedVersion: '1536' });
  });

  it('emails the new assignee but not the person who sent it', async () => {
    const { service, sent, mails } = setup([['items(42)', {}]]);
    await service.applyChanges(REQUEST, { assignedTo: { id: 9, name: 'Tom', email: 'tom@contoso.com' } });
    expect(sent[0].body).toEqual({ NewReply: '', AssignedToId: 9 });
    expect(mails.map(m => m.to)).toEqual(['tom@contoso.com']);
  });

  it('emails people who are mentioned, in a way that can’t be answered into the conversation', async () => {
    const { service, mails } = setup([]);
    expect(await service.emailMentions(REQUEST, '@Tom Baker can you look?', [{ id: 9, name: 'Tom Baker', email: 'tom@contoso.com' }], true)).toBeUndefined();
    expect(mails[0].to).toBe('tom@contoso.com');
    expect(mails[0].text).toContain('can you look?');
    expect(mails[0].subject).not.toContain('#');
  });

  it('uses the sign-in address of people whose email address SharePoint has not filled in', async () => {
    const { service } = setup([
      ['sitegroups', { value: [
        { Id: 9, Title: 'Tom Baker', Email: '', LoginName: 'i:0#.f|membership|tom@contoso.com', PrincipalType: 1 },
        { Id: 10, Title: 'A Guest', Email: '', LoginName: 'i:0#.f|membership|guest_x.com#ext#@contoso.onmicrosoft.com', PrincipalType: 1 }
      ] }],
      ['currentuser', { Id: 5, Title: 'Priya Shah', Email: 'priya@contoso.com', LoginName: 'i:0#.f|membership|other@contoso.com' }]
    ]);
    const staff = await service.getStaff('it', '');
    expect(staff.map(s => s.email)).toEqual(['', 'priya@contoso.com', 'tom@contoso.com']);
    expect(await service.emailMentions(REQUEST, 'x', staff, true)).toBe('That was saved, but someone you mentioned couldn’t be emailed. A Guest: SharePoint has no email address for them.');
  });

  it('says why an email was not sent', () => {
    expect(explainMailError({ statusCode: 403, code: 'ErrorAccessDenied', message: 'Access is denied.' })).toContain('approved');
    expect(explainMailError(new Error('AADSTS65001: The user or administrator has not consented'))).toContain('approved');
    expect(explainMailError({ statusCode: 404, code: 'MailboxNotEnabledForRESTAPI', message: 'The mailbox is inactive.' })).toContain('mailbox');
    expect(explainMailError({ statusCode: 429, message: 'Too many requests' })).toBe('Microsoft 365 said: Too many requests');
  });

  it('passes a request on without its private notes', async () => {
    const { service, sent, mails } = setup([
      ['items(42)/versions', { value: [{ VersionId: 1024, Created: '2026-01-02T00:00:00', Updates: 'Is it the boiler?', Status: 'New', Editor: { LookupId: 9, LookupValue: 'Priya' }, Author: { LookupId: 7 } }] }],
      ['IT Support Notes', { value: [{ Id: 1, Note: 'secret', Created: '2026-01-02T00:00:00Z' }] }],
      ['AttachmentFiles', { value: [] }], ['items(42)', { OData__UIVersionString: '2.0', Created: '2026-01-01T00:00:00Z', Modified: '2026-01-02T00:00:00Z' }], ['Site Team Requests', { Id: 7 }], SETTINGS
    ]);
    await service.getSettings();
    expect(await service.passOn(REQUEST, 'siteTeam')).toBe(7);
    const created = sent.filter(s => s.url.indexOf('Site Team Requests') !== -1)[0].body;
    expect(created.Description).toContain('Priya: Is it the boiler?');
    expect(JSON.stringify(created)).not.toContain('secret');
    expect(parsePerson(created.OnBehalfOf as string)).toEqual(SAM);
    expect(mails.map(m => m.to)).toEqual(['sam@contoso.com', 'site@contoso.com']);
  });

  it('sends from the team’s address, or says why it couldn’t', async () => {
    const reply = { reply: 'On our way' };
    const allowed = setup([SETTINGS, ['items(42)', { OData__UIVersionString: '3.0' }]]);
    await allowed.service.getSettings();
    expect(await allowed.service.applyChanges(REQUEST, reply)).toBeUndefined();
    expect(allowed.mails).toMatchObject([{ to: 'sam@contoso.com', from: 'it@contoso.com', subject: '[IT Support #42] No picture' }]);

    const refused = setup([SETTINGS, ['items(42)', { OData__UIVersionString: '3.0' }]], true, false);
    await refused.service.getSettings();
    expect(await refused.service.applyChanges(REQUEST, reply)).toContain('isn’t allowed to send as it@contoso.com');
    expect(refused.mails).toHaveLength(1);
    expect(refused.mails[0]).toMatchObject({ to: 'sam@contoso.com', from: undefined, replyTo: 'it@contoso.com' });
    // It was sent, so the flow must not send it again.
    expect(refused.sent).toHaveLength(1);
  });

  it('replies to everyone, unless told not to', async () => {
    const { service, mails } = setup([SETTINGS, ['items(42)', { OData__UIVersionString: '3.0' }]]);
    await service.getSettings();
    const request = { ...REQUEST, cc: ['alex@contoso.com', 'sam@contoso.com'] };
    await service.applyChanges(request, { reply: 'Hello' });
    await service.applyChanges(request, { reply: 'Just you', onlyReporter: true });
    await service.applyChanges(request, { status: 'Resolved' });
    await service.applyChanges(request, { assignedTo: { id: 9, name: 'Tom', email: 'tom@contoso.com' } });
    await service.emailMentions(request, 'x', [{ id: 9, name: 'Tom', email: 'tom@contoso.com' }], true);
    expect(mails.map(m => [m.to, m.cc])).toEqual([['sam@contoso.com', ['alex@contoso.com']], ['sam@contoso.com', []], ['sam@contoso.com', ['alex@contoso.com']],
      ['tom@contoso.com', []], ['tom@contoso.com', []]]);
  });

  it('brings the sites that staff can manage into one queue', async () => {
    const manage = { EffectiveBasePermissions: { Low: '4294705151' } };
    const contribute = { EffectiveBasePermissions: { Low: '1011028719' } };
    const item = (Title: string): unknown => ({ value: [{ Id: 1, Title, Created: '2026-01-01T00:00:00Z', Modified: '2026-01-01T00:00:00Z', Author: { Title: 'Sam' } }] });
    const { service, sent } = setup([SETTINGS,
      ['SupportHubSites', { value: [{ Id: 1, Title: 'Riverside', SetUpAs: 'Main' }, { Id: 2, Title: 'Hillside', SetUpAs: 'Hillside' }, { Id: 3, Title: 'Other', SetUpAs: 'Other' }] }],
      ['SupportHubRequests-hillside\')?', manage], ['SupportHubRequests-hillside\')/items(1)', {}], ['SupportHubRequests-hillside\')/items', item('Hill')], ['SupportHubRequests-other\')?', contribute], ['SupportHubRequests-other', item('Secret')],
      ['IT Support Requests\')?', manage], ['IT Support Requests\')/items', item('River')], ['Site Team Requests\')?', contribute],
      ['IT Support Staff - Hillside', { value: [{ Id: 9, Title: 'Tom Baker', Email: 'tom@contoso.com', PrincipalType: 1 }] }], ['currentuser', { Id: 5, Title: 'Priya Shah', Email: 'priya@contoso.com' }]
    ]);
    await service.getSettings();
    expect(await service.getMyTeams()).toEqual(['it']);
    expect((await service.getQueue('it', false)).requests.map(x => [x.site, x.id, x.subject])).toEqual([['', 1, 'River'], ['hillside', 1, 'Hill']]);
    expect((await service.getStaff('it', 'hillside')).map(x => x.name)).toEqual(['Priya Shah', 'Tom Baker']);
    await service.markRead({ ...REQUEST, site: 'hillside', id: 1 });
    expect(sent[0].url).toContain('/Lists/SupportHubRequests-hillside\')/items(1)');
  });

  it('keeps going when SharePoint can’t be reached, and says why', async () => {
    const manage = { EffectiveBasePermissions: { Low: '4294705151' } };
    const item = { value: [{ Id: 1, Title: 'x', Created: '2026-01-01T00:00:00Z', Modified: '2026-01-01T00:00:00Z' }] };
    const answers: [string, unknown][] = [['EffectiveBasePermissions', manage], ['items?', item]];
    const { service } = setup(answers);
    expect((await service.getQueue('it', false)).requests).toHaveLength(1);
    // The check of what they can manage fails later on. That must not look like having no access, and so no requests.
    const now = jest.spyOn(Date, 'now').mockReturnValue(Date.now() + 11 * 60000);
    answers.splice(0, 1);
    expect(await service.getQueue('it', false)).toMatchObject({ requests: [{ id: 1 }], failedSites: [] });
    now.mockRestore();
    answers.splice(0, 1);
    expect(await service.getQueue('it', false)).toEqual({ requests: [], failedSites: [''], problem: 'SharePoint returned 404 ' });
    expect(explainLoadError(new TypeError('Failed to fetch'))).toContain('dropped');
    expect(explainLoadError(new Error('SharePoint returned 401 Unauthorized'))).toContain('sign-in');
  });

  it('links a passed-on request to the person when the team opens its queue', async () => {
    const { service, sent } = setup([['EffectiveBasePermissions', { EffectiveBasePermissions: { Low: '4294705151' } }], ['ValidateUpdateListItem', { value: [{ HasException: false }] }], ['items(7)', {}],
      ['items?', { value: [{ Id: 7, Title: 'x', Created: '2026-01-01T00:00:00Z', Modified: '2026-01-01T00:00:00Z', OnBehalfOf: JSON.stringify(SAM), Author: { Title: 'Priya' } }] }]]);
    expect((await service.getQueue('siteTeam', false)).requests[0].reporter).toEqual(SAM);
    expect(JSON.stringify(sent[0].body)).toContain('membership|sam@contoso.com');
    expect(sent).toHaveLength(1);
    expect(JSON.stringify(sent[0].body)).toContain('{"FieldName":"OnBehalfOf","FieldValue":""}');
  });

  it('builds the conversation and history from the versions', () => {
    const sam = { Editor: { LookupId: 7, LookupValue: 'Sam' }, Author: { LookupId: 7 } };
    const priya = { Editor: { LookupId: 9, LookupValue: 'Priya' }, Author: { LookupId: 7 } };
    const entries = buildThread([
      { VersionId: 1536, Created: '2026-01-03T00:00:00', Status: 'In progress', AssignedTo: { LookupValue: 'Priya' }, Updates: 'Thanks', ...sam },
      { VersionId: 1024, Created: '2026-01-02T00:00:00', Status: 'In progress', AssignedTo: { LookupValue: 'Priya' }, ...priya },
      { VersionId: 512, Created: '2026-01-01T00:00:00', Status: 'New', ...sam }
    ]);
    expect(entries.map(e => `${e.kind}: ${e.text}`)).toEqual(['change: New to In progress', 'change: Assigned to Priya', 'reply: Thanks']);
    expect(entries[2].fromReporter).toBe(true);
  });

  it('leaves only the new text in an email reply', () => {
    const outlook = 'Yes, any time after 2.\r\n\r\nThanks\r\nSam\r\n\r\nFrom: Priya Shah <priya@contoso.com>\r\nSent: 21 December 2026 09:25\r\nTo: Sam Reid\r\nSubject: [IT Support #42] No picture\r\n\r\nIs the room free?';
    expect(cleanEmail(outlook)).toBe('Yes, any time after 2.\n\nThanks\nSam');
    expect(cleanEmail('Fixed now\n\nOn Mon, 21 Dec 2026 at 09:25, Priya Shah <priya@contoso.com> wrote:\n> Is it ok?')).toBe('Fixed now');
    expect(cleanEmail('OK\n\nSent from my iPhone\n\n--- Reply above this line ---\n\nHello')).toBe('OK');
    expect(cleanEmail('It came from: the store room\nplease collect')).toBe('It came from: the store room\nplease collect');
  });

  it('shows who really sent an email reply, but not on their say-so', () => {
    const author = { LookupId: 7, LookupValue: 'Sam Reid', Email: 'sam@contoso.com' };
    const base = { VersionId: 1, Created: '', Author: author };
    const flow = { LookupId: 99, LookupValue: 'Helpdesk Flow' };
    expect(readEntry({ ...base, Editor: flow, Updates: '[Email from Sam Reid <sam@contoso.com>]\nHi' })).toEqual({ author: 'Sam Reid', text: 'Hi', mine: true, byEmail: true });
    expect(readEntry({ ...base, Editor: flow, Updates: '[Email from Priya Shah <priya@contoso.com>]\nHi' }).mine).toBe(false);
    expect(readEntry({ ...base, Editor: author, Updates: '[Email from Priya Shah <priya@contoso.com>]\nHi' })).toMatchObject({ author: 'Sam Reid', byEmail: false });
  });

  it('adds up the report', () => {
    const report = buildReport([
      { Created: '2026-05-10T09:00:00', Modified: '2026-05-10T09:00:00', Status: 'Resolved', Category: 'PC', ResolvedDate: '2026-05-10T13:00:00' },
      { Created: '2026-06-01T09:00:00', Modified: '2026-06-01T11:00:00', Status: 'Resolved', Category: 'PC' },
      { Created: '2026-06-02T09:00:00', Modified: '2026-06-02T09:00:00', Status: 'New', Category: 'Laptop' },
      { Created: '2025-06-02T09:00:00', Modified: '2025-06-02T09:00:00', Status: 'New', Category: 'Laptop' }
    ], new Date('2026-06-15T00:00:00'));
    expect(report.months).toHaveLength(6);
    expect(report.months.slice(4).map(m => [m.opened, m.resolved])).toEqual([[1, 1], [2, 1]]);
    expect(report.categories).toEqual([{ name: 'PC', count: 2 }, { name: 'Laptop', count: 1 }]);
    expect(report.averageHours).toBe(3);
  });
});
