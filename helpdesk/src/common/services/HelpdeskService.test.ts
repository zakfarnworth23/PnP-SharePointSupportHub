jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }), { virtual: true });

import { explainMailError } from './SupportHubService';
import { buildReport, buildThread, HelpdeskService, parsePerson, type IDeskRequest } from './HelpdeskService';
import { cleanEmail, readEntry, type IServiceContext } from './SupportHubService';

const SAM = { name: 'Sam Reid', email: 'sam@contoso.com', key: 'i:0#.f|membership|sam@contoso.com' };
const REQUEST: IDeskRequest = {
  team: 'it', id: 42, subject: 'No picture', status: 'New', created: '2026-01-01T00:00:00Z', modified: '2026-01-01T00:00:00Z',
  location: 'Room 7', category: 'Audio Visual', equipment: 'Projector', description: 'Blank', lastChangedByMe: false,
  priority: 'High', reporter: SAM, newReply: true
};

/** Answers each address with the first matching entry, and records what was sent. */
function setup(answers: [string, unknown][], mailWorks: boolean = true): { service: HelpdeskService; sent: { url: string; body: Record<string, unknown> }[]; mails: { subject: string; to: string; text: string }[] } {
  const sent: { url: string; body: Record<string, unknown> }[] = [];
  const mails: { subject: string; to: string; text: string }[] = [];
  const reply = (url: string): unknown => {
    const answer = answers.filter(([part]) => decodeURIComponent(url).indexOf(part) !== -1)[0];
    return { ok: !!answer, status: answer ? 200 : 403, statusText: '', json: async () => answer?.[1] };
  };
  const context = {
    spHttpClient: {
      get: async (url: string) => reply(url),
      post: async (url: string, _: unknown, options: { body: string }) => {
        sent.push({ url: decodeURIComponent(url), body: JSON.parse(options.body) });
        return reply(url);
      }
    },
    msGraphClientFactory: { getClient: async () => ({ api: () => ({ post: async ({ message }: { message: { subject: string; toRecipients: { emailAddress: { address: string } }[]; body: { content: string } } }) => {
      if (!mailWorks) { throw new Error('no'); }
      mails.push({ subject: message.subject, to: message.toRecipients[0].emailAddress.address, text: message.body.content });
    } }) }) },
    pageContext: { web: { absoluteUrl: 'https://contoso.sharepoint.com/sites/SupportHub' } }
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
    expect(mails[0].text).toContain('changed to: Resolved');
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
    const staff = await service.getStaff('it');
    expect(staff.map(s => s.email)).toEqual(['', 'priya@contoso.com', 'tom@contoso.com']);
    expect(await service.emailMentions(REQUEST, 'x', staff, true)).toBe('A Guest: SharePoint has no email address for them.');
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
      ['AttachmentFiles', { value: [] }], ['items(42)', { OData__UIVersionString: '2.0', Created: '2026-01-01T00:00:00Z', Modified: '2026-01-02T00:00:00Z' }], ['Site Team Requests', { Id: 7 }]
    ]);
    expect(await service.passOn(REQUEST, 'siteTeam', 'site@contoso.com')).toBe(7);
    const created = sent.filter(s => s.url.indexOf('Site Team Requests') !== -1)[0].body;
    expect(created.Description).toContain('Priya: Is it the boiler?');
    expect(JSON.stringify(created)).not.toContain('secret');
    expect(parsePerson(created.OnBehalfOf as string)).toEqual(SAM);
    expect(mails.map(m => m.to)).toEqual(['sam@contoso.com', 'site@contoso.com']);
  });

  it('links a passed-on request to the person when the team opens its queue', async () => {
    const { service, sent } = setup([['ValidateUpdateListItem', { value: [{ HasException: false }] }], ['items(7)', {}],
      ['items?', { value: [{ Id: 7, Title: 'x', Created: '2026-01-01T00:00:00Z', Modified: '2026-01-01T00:00:00Z', OnBehalfOf: JSON.stringify(SAM), Author: { Title: 'Priya' } }] }]]);
    expect((await service.getQueue('siteTeam', false))[0].reporter).toEqual(SAM);
    expect(JSON.stringify(sent[0].body)).toContain('membership|sam@contoso.com');
    expect(sent[1].body).toEqual({ OnBehalfOf: '' });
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
