jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }), { virtual: true });

import { DEFAULT_SETTINGS, matchesFilter, type ISupportHubService, type ITrackedRequest } from './ISupportHubService';
import { findUnread, markSeen } from './unread';
import { contrast, createHubTheme } from '../theme';
import { attachmentNames, correctVersionDates, httpsUrl, readCc, readSites, siteKey, SupportHubService, type IServiceContext } from './SupportHubService';
import { buildEmail, REPLY_ABOVE, type IEmailContent } from './emails';

const REQUEST = {
  name: 'Alex Morgan', email: 'alex@contoso.com', site: '', cc: [], location: 'Room 12', category: 'Audio Visual', equipment: 'Projector',
  priority: 'High', subject: 'No picture <b>', description: 'Blank since 9am',
  attachments: [{ name: 'photo.jpg', contentType: 'image/jpeg', size: 3, content: 'QUJD' }]
};

const TRACKED: ITrackedRequest = {
  team: 'it', site: '', id: 42, subject: 'No picture', status: 'In progress', created: '2026-01-01T00:00:00Z', modified: '2026-01-01T00:00:00Z',
  location: 'Room 12', category: 'Audio Visual', equipment: 'Projector', description: 'Blank', cc: [], raisedBy: '', lastChangedByMe: false
};

function setup(body: unknown, ok: boolean = true): { service: SupportHubService; get: jest.Mock; post: jest.Mock; mail: jest.Mock; api: jest.Mock } {
  const response = { ok, status: ok ? 200 : 403, statusText: ok ? 'OK' : 'Forbidden', json: async () => body };
  const get = jest.fn().mockResolvedValue(response);
  const post = jest.fn().mockResolvedValue(response);
  const mail = jest.fn().mockResolvedValue(undefined);
  const api = jest.fn(() => ({ post: mail }));
  const user = { displayName: 'Alex Morgan' };
  const context = {
    spHttpClient: { get, post },
    msGraphClientFactory: { getClient: async () => ({ api }) },
    pageContext: { web: { absoluteUrl: 'https://contoso.sharepoint.com/sites/other' }, user }
  } as unknown as IServiceContext;
  return { service: new SupportHubService(context), get, post, mail, api };
}

const EMAILS = [{ Id: 1, Title: 'ITSupportEmail', SettingValue: 'it@contoso.com' }, { Id: 2, Title: 'SiteTeamEmail', SettingValue: 'site@contoso.com' }];

/** A service that answers each address with the first matching entry, or 404. */
function hub(answers: [string, unknown][], refuse?: (message: Record<string, unknown>) => unknown): { service: SupportHubService; asked: string[]; posted: { url: string; body: Record<string, unknown> }[]; mails: Record<string, unknown>[] } {
  const asked: string[] = [];
  const posted: { url: string; body: Record<string, unknown> }[] = [];
  const mails: Record<string, unknown>[] = [];
  const reply = (url: string): unknown => {
    const answer = answers.filter(([part]) => decodeURIComponent(url).indexOf(part) !== -1)[0];
    return { ok: !!answer, status: answer ? 200 : 404, statusText: 'x', json: async () => answer?.[1] };
  };
  const context = {
    spHttpClient: {
      get: async (url: string) => { asked.push(decodeURIComponent(url)); return reply(url); },
      post: async (url: string, _: unknown, options: { body: string }) => { posted.push({ url: decodeURIComponent(url), body: typeof options.body === 'string' ? JSON.parse(options.body) : {} }); return reply(url); }
    },
    msGraphClientFactory: { getClient: async () => ({ api: () => ({ post: async ({ message }: { message: Record<string, unknown> }) => {
      const problem: unknown = refuse?.(message);
      if (problem) { throw problem; }
      mails.push(message);
    } }) }) },
    pageContext: { web: { absoluteUrl: 'https://contoso.sharepoint.com/sites/other' }, user: { displayName: 'Alex Morgan' } }
  } as unknown as IServiceContext;
  return { service: new SupportHubService(context), asked, posted, mails };
}
const SITES = ['SupportHubSites', { value: [
  { Id: 2, Title: 'Hillside House', SetUpAs: 'Hillside', InUse: 'Yes', ITSupportEmail: 'hill@contoso.com', SendFrom: 'Staff member' },
  { Id: 1, Title: 'Riverside', SetUpAs: 'Main' },
  { Id: 3, Title: 'Not ready yet' }, { Id: 4, Title: 'Closed', SetUpAs: 'Closed', InUse: 'No' }, { Id: 5, Title: 'Locked', SetUpAs: 'Locked' }
] }] as [string, unknown];

describe('SupportHubService', () => {
  beforeEach(() => { sessionStorage.clear(); localStorage.clear(); });

  it('reads settings from the hub site and falls back to defaults', async () => {
    const { service, get } = setup({ value: [
      { Title: 'ITSupportEmail', SettingValue: ' it@contoso.com ' },
      { Title: 'SiteTeamEmail', SettingValue: 'site@contoso.com' },
      { Title: 'LogoUrl', SettingValue: '/sites/SupportHub/SiteAssets/logo.png' },
      { Title: 'SiteTeamUrl', SettingValue: 'http://insecure.example.com' },
      { Title: 'OrganisationName', SettingValue: null },
      { Title: 'TrackRequests', SettingValue: 'No' }
    ] });
    const settings = await service.getSettings();
    expect(get.mock.calls[0][0]).toContain('https://contoso.sharepoint.com/sites/SupportHub/_api/');
    expect(settings.teamEmails).toEqual({ it: 'it@contoso.com', siteTeam: 'site@contoso.com' });
    expect(settings.logoUrl).toBe('https://contoso.sharepoint.com/sites/SupportHub/SiteAssets/logo.png');
    expect(settings.trackRequests).toBe(false);
    expect(settings.siteTeamUrl).toBe('');
    expect(settings.organisationName).toBe('Support Hub');
  });

  it('emails every answer and attachment to IT, without touching a list', async () => {
    const { service, mail, api, post } = setup({ value: EMAILS });
    await service.getSettings();
    expect(await service.sendSupportRequest('it', REQUEST)).toBe(true);
    expect(api).toHaveBeenCalledWith('/me/sendMail');
    expect(post).not.toHaveBeenCalled();
    const { message } = mail.mock.calls[0][0];
    expect(message.toRecipients[0].emailAddress.address).toBe('it@contoso.com');
    // It comes from the person, not the team.
    expect(message.from).toBeUndefined();
    expect(message.subject).toBe('[IT Support] No picture <b>');
    expect(message.body.contentType).toBe('HTML');
    ['Alex Morgan (alex@contoso.com)', 'Room 12', 'Audio Visual', 'Projector', 'High', 'Blank since 9am', 'photo.jpg', 'No picture &lt;b&gt;']
      .forEach(answer => expect(message.body.content).toContain(answer));
    expect(message.body.content).not.toContain('<b>');
    expect(message.attachments).toEqual([
      { '@odata.type': '#microsoft.graph.fileAttachment', name: 'photo.jpg', contentType: 'image/jpeg', contentBytes: 'QUJD' }
    ]);
    await service.sendSupportRequest('it', { ...REQUEST, category: 'PC' });
    expect(mail.mock.calls[1][0].message.body.content).not.toContain('Projector');
  });

  it('copies people in, and keeps them with the request', async () => {
    const { service, mail, post } = setup({ value: EMAILS, Id: 5 });
    await service.getSettings();
    // The team's own address and repeats are left out of the email.
    const cc = ['jo@contoso.com', 'IT@contoso.com'];
    await service.saveRequest('it', { ...REQUEST, attachments: [], cc });
    expect(JSON.parse(post.mock.calls[0][2].body).Cc).toBe('jo@contoso.com;IT@contoso.com');
    await service.sendSupportRequest('it', { ...REQUEST, cc }, 5);
    await service.emailUpdate({ ...TRACKED, cc }, 'Hi');
    expect(mail.mock.calls.map(call => call[0].message.ccRecipients)).toEqual([[{ emailAddress: { address: 'jo@contoso.com' } }], [{ emailAddress: { address: 'jo@contoso.com' } }]]);
    await service.setCc(TRACKED, ['a@contoso.com']);
    expect(JSON.parse(post.mock.calls[1][2].body)).toEqual({ Cc: 'a@contoso.com' });
    expect(readCc(' Jo@contoso.com;;jo@contoso.com; nobody ;x@y.z')).toEqual(['jo@contoso.com', 'x@y.z']);
    expect(readCc(null)).toEqual([]);
  });

  it('raises a request for someone else, who becomes its owner', async () => {
    const nia = { name: 'Nia Thomas', email: 'nia@contoso.com', key: 'i:0#.f|membership|nia@contoso.com' };
    const request = { ...REQUEST, onBehalfOf: nia, cc: ['alex@contoso.com'] };
    const { service, posted, mails } = hub([
      ['Support Hub Settings', { value: EMAILS }], ['ValidateUpdateListItem', { value: [{ HasException: false }] }], ['AttachmentFiles', {}], ['currentuser', { Id: 5 }],
      ['IT Support Requests', { Id: 8, value: [{ Id: 8, Title: 'For Nia', OnBehalfOf: JSON.stringify(nia) }, { Id: 9, Title: 'Mine', RaisedBy: 'Sam' }] }]
    ]);
    await service.getSettings();
    expect(await service.saveRequest('it', request)).toEqual({ id: 8, attachmentsSaved: true });
    expect(posted[0].body).toMatchObject({ OnBehalfOf: JSON.stringify(nia), RaisedBy: 'Alex Morgan', Cc: 'alex@contoso.com' });
    // Handing it over comes after the files, because Alex can't change it after that.
    expect(posted[posted.length - 1].url).toContain('items(8)/ValidateUpdateListItem');
    expect(posted[posted.length - 1].body.formValues).toEqual([{ FieldName: 'Author', FieldValue: JSON.stringify([{ Key: nia.key }]) }, { FieldName: 'OnBehalfOf', FieldValue: '' }]);
    expect(await service.sendSupportRequest('it', request, 8)).toBe(true);
    expect(mails.map(m => (m.toRecipients as { emailAddress: { address: string } }[])[0].emailAddress.address)).toEqual(['it@contoso.com', 'nia@contoso.com']);
    expect((mails[0].body as { content: string }).content).toContain('Nia Thomas (nia@contoso.com)');
    // It comes from Alex, who can't send as the team, with answers going to the team.
    expect(mails[1]).toMatchObject({ subject: '[IT Support #8] No picture <b>', replyTo: [{ emailAddress: { address: 'it@contoso.com' } }] });
    expect(mails[1].from).toBeUndefined();
    // Until it has been handed over, it isn't shown to Alex as their own.
    expect((await service.getMyRequests('it')).map(x => [x.subject, x.raisedBy])).toEqual([['Mine', 'Sam']]);
  });

  it('still saves a request for someone else if SharePoint won’t let the user hand it over', async () => {
    const nia = { name: 'Nia Thomas', email: 'nia@contoso.com', key: 'k' };
    const { service } = hub([['Support Hub Settings', { value: EMAILS }], ['ValidateUpdateListItem', { value: [{ HasException: true }] }], ['IT Support Requests', { Id: 8 }]]);
    await service.getSettings();
    expect(await service.saveRequest('it', { ...REQUEST, attachments: [], onBehalfOf: nia })).toEqual({ id: 8, attachmentsSaved: true });
  });

  it('does not send an email without an address', async () => {
    const { service, mail } = setup({});
    await expect(service.sendSupportRequest('it', REQUEST)).rejects.toThrow();
    expect(mail).not.toHaveBeenCalled();
  });

  it('reports a refusal from SharePoint', async () => {
    await expect(setup({}, false).service.addUpdate(TRACKED, 'x')).rejects.toThrow('403');
  });

  it('tracks requests unless told not to', async () => {
    expect((await setup({ value: [] }).service.getSettings()).trackRequests).toBe(true);
  });

  it('saves a tracked request with its attachments, and links to it in the email', async () => {
    const { service, post, mail } = setup({ Id: 42, value: EMAILS });
    await service.getSettings();
    expect(await service.saveRequest('it', REQUEST)).toEqual({ id: 42, attachmentsSaved: true });
    expect(JSON.parse(post.mock.calls[0][2].body)).toMatchObject({ Title: 'No picture <b>', Location: 'Room 12', Equipment: 'Projector' });
    expect(post.mock.calls[1][0]).toContain("/items(42)/AttachmentFiles/add(FileName='photo.jpg')");
    expect(Array.from(new Uint8Array(post.mock.calls[1][2].body))).toEqual([65, 66, 67]);
    await service.sendSupportRequest('it', REQUEST, 42);
    expect(mail.mock.calls[0][0].message.subject).toContain('#42');
    expect(mail.mock.calls[0][0].message.body.content).toContain('/Lists/SupportHubRequests/DispForm.aspx?ID=42');
  });

  it('reads the Updates column history, adds to it and emails IT', async () => {
    const { service, get, post, mail } = setup({ Created: '2026-01-01T00:00:00Z', Modified: '2026-01-03T00:00:00Z', value: [
      { VersionId: 1536, Created: '2026-01-03T00:00:00', Updates: 'Fixed', Status: 'New', Editor: { LookupId: 9, LookupValue: 'IT' }, Author: { LookupId: 7 } },
      { VersionId: 1024, Created: '2026-01-02T00:00:00Z', Updates: null, Status: 'New', Editor: { LookupId: 9, LookupValue: 'IT' }, Author: { LookupId: 7 } },
      { VersionId: 512, Created: '2026-01-01T00:00:00Z', Updates: 'Hi', Status: 'New', Editor: { LookupId: 7, LookupValue: 'Alex' }, Author: { LookupId: 7 } }
    ] });
    expect((await service.getUpdates(TRACKED)).map(u => `${u.author}: ${u.text}`)).toEqual(['IT: Fixed', 'Alex: Hi']);
    expect(get.mock.calls[0][0]).toContain('/items(42)/versions');
    // The IT entry is the team's latest activity.
    expect((await service.getUpdates(TRACKED)).map(u => [u.created, u.mine])).toEqual([['2026-01-03T00:00:00.000Z', false], ['2026-01-01T00:00:00.000Z', true]]);
    expect(await service.getLatestTeamActivity(TRACKED)).toBe('2026-01-03T00:00:00.000Z');
    // Replying to a request that was waiting for the person puts it back in progress.
    await service.addUpdate({ ...TRACKED, status: 'Waiting for reply' }, 'Thanks');
    expect(post.mock.calls[0][2].headers['X-HTTP-Method']).toBe('MERGE');
    expect(JSON.parse(post.mock.calls[0][2].body)).toEqual({ Updates: 'Thanks', Status: 'In progress', NewReply: 'Yes' });
    expect(mail).not.toHaveBeenCalled();
  });

  it('keeps resolved requests out of Open', () => {
    const open: ITrackedRequest = { ...TRACKED, status: 'Waiting for reply' };
    const resolved: ITrackedRequest = { ...TRACKED, status: 'Resolved' };
    expect([open, resolved].map(r => matchesFilter(r, 'Open'))).toEqual([true, false]);
    expect([open, resolved].map(r => matchesFilter(r, 'Resolved'))).toEqual([false, true]);
    expect([open, resolved].map(r => matchesFilter(r, 'All'))).toEqual([true, true]);
  });

  it('uses each team’s own site once the settings are loaded', async () => {
    const { service, get, post, mail } = setup({ Id: 7, value: [
      { Title: 'ITSiteUrl', SettingValue: 'https://contoso.sharepoint.com/sites/IT/' },
      { Title: 'SiteTeamSiteUrl', SettingValue: 'https://elsewhere.example.com/sites/Premises' }, ...EMAILS
    ] });
    await service.getSettings();
    await service.getMyRequests('it');
    expect(get.mock.calls[2][0]).toContain('https://contoso.sharepoint.com/sites/IT/_api/web/currentuser');
    expect(get.mock.calls[3][0]).toContain('https://contoso.sharepoint.com/sites/IT/_api/web/lists/');
    await service.sendSupportRequest('it', REQUEST, 7);
    expect(mail.mock.calls[0][0].message.body.content).toContain('/sites/IT/Lists/SupportHubRequests/DispForm.aspx?ID=7');
    // A site outside the tenant is ignored.
    await service.saveRequest('siteTeam', { ...REQUEST, attachments: [] });
    expect(post.mock.calls[0][0]).toContain('https://contoso.sharepoint.com/sites/SupportHub/_api/');
  });

  it('takes the form choices from the list columns, or uses the built-in ones', async () => {
    const fromList = setup({ value: [{ InternalName: 'Category', Choices: ['Printer', 'Phone'] }, { InternalName: 'Equipment', Choices: ['Camera'] }] });
    expect(await fromList.service.getFormChoices('it')).toEqual({ categories: ['Printer', 'Phone'], equipment: ['Camera'] });
    expect(decodeURIComponent(fromList.get.mock.calls[0][0])).toContain("getByTitle('IT Support Requests')/fields");
    const oldTextColumn = setup({ value: [{ InternalName: 'Category' }] });
    expect((await oldTextColumn.service.getFormChoices('siteTeam')).categories).toContain('Cleaning');
    expect((await setup({}, false).service.getFormChoices('it')).categories).toContain('Laptop');
  });

  it('keeps Site Team requests in their own list, with their own emails', async () => {
    const { service, get, post, mail } = setup({ Id: 7, value: EMAILS });
    await service.getSettings();
    get.mockClear();
    await service.saveRequest('siteTeam', { ...REQUEST, category: 'Repairs', equipment: '', attachments: [] });
    expect(decodeURIComponent(post.mock.calls[0][0])).toContain("getByTitle('Site Team Requests')");
    expect(JSON.parse(post.mock.calls[0][2].body)).not.toHaveProperty('Equipment');
    await service.getMyRequests('siteTeam');
    expect(decodeURIComponent(get.mock.calls[1][0])).toContain("getByTitle('Site Team Requests')");
    expect(get.mock.calls[1][0]).not.toContain('Equipment');
    await service.sendSupportRequest('siteTeam', REQUEST, 7);
    const { message } = mail.mock.calls[0][0];
    expect(message.subject).toContain('[Site Team #7]');
    expect(message.toRecipients[0].emailAddress.address).toBe('site@contoso.com');
    expect(message.body.content).toContain('/Lists/SiteTeamRequests/DispForm.aspx?ID=7');
  });

  it('saves only the settings that changed, and only lets owners do it', async () => {
    const { service, post } = setup({ value: [
      { Id: 1, Title: 'TabText', SettingValue: 'Support' }, { Id: 2, Title: 'AccentColour', SettingValue: '#111111' },
      { Id: 3, Title: 'OrganisationName', SettingValue: 'Support Hub' }
    ] });
    await service.saveSettings({ ...DEFAULT_SETTINGS, accentColour: '#aa0000', welcomeTitle: 'Hello' });
    const sent = post.mock.calls.map(call => [/items\(\d+\)$/.exec(call[0])?.[0], JSON.parse(call[2].body)]);
    expect(sent).toContainEqual(['items(2)', { SettingValue: '#aa0000' }]);
    expect(sent).toContainEqual([undefined, { Title: 'WelcomeTitle', SettingValue: 'Hello' }]);
    expect(sent.filter(([url]) => url === 'items(1)' || url === 'items(3)')).toEqual([]);
    expect(await setup({ EffectiveBasePermissions: { Low: '4294705151' } }).service.canCustomise()).toBe(true);
    // Edit, which site members have, and then Read.
    expect(await setup({ EffectiveBasePermissions: { Low: '1011030767' } }).service.canCustomise()).toBe(false);
    expect(await setup({ EffectiveBasePermissions: { Low: '138612833' } }).service.canCustomise()).toBe(false);
  });

  it('uses the customised names in the panel and in emails', async () => {
    const { service, mail } = setup({ value: [
      { Id: 1, Title: 'SiteTeamName', SettingValue: 'Premises' }, { Id: 2, Title: 'AccentColour', SettingValue: 'red' }, ...EMAILS
    ] });
    const settings = await service.getSettings();
    expect(settings.teams.siteTeam.sentenceName).toBe('Premises');
    expect(settings.teams.it.sentenceName).toBe('IT');
    expect(settings.accentColour).toBe('');
    await service.sendSupportRequest('siteTeam', REQUEST, 7);
    expect(mail.mock.calls[0][0].message.subject).toContain('[Premises #7]');
  });

  it('finds requests a team has changed since the user last looked', async () => {
    const changed: ITrackedRequest = { ...TRACKED, modified: '2026-01-05T00:00:00Z' };
    const fake = (activity: string | undefined, request: ITrackedRequest = changed): ISupportHubService => ({
      getMyRequests: async (team: string) => team === 'it' ? [request] : [], getLatestTeamActivity: async () => activity
    } as unknown as ISupportHubService);
    expect(await findUnread(fake('2026-01-05T00:00:00Z'), 'a')).toEqual(['it-42']);
    expect(await findUnread(fake('2026-01-05T00:00:00Z', { ...changed, lastChangedByMe: true }), 'a')).toEqual([]);
    markSeen('a', changed, changed.modified);
    expect(await findUnread(fake('2026-01-05T00:00:00Z'), 'a')).toEqual([]);
    // Only the flow's note changed.
    expect(await findUnread(fake(undefined), 'b')).toEqual([]);
  });

  it('keeps any chosen colour readable in light and dark mode', () => {
    ['#ffff00', '#000000', '#ffffff', '#03787c', '#c50f1f'].forEach(colour => [false, true].forEach(dark => {
      const vars = createHubTheme(colour, dark).vars as Record<string, string>;
      expect(contrast(vars['--hub-accent'], vars['--hub-card'])).toBeGreaterThanOrEqual(4.4);
      expect(contrast(vars['--hub-on-accent'], vars['--hub-accent'])).toBeGreaterThanOrEqual(4.4);
    }));
  });

  it('lets the person close their own request', async () => {
    const { service, post, mail } = setup({ OData__UIVersionString: '4.0', value: EMAILS });
    await service.getSettings();
    await service.closeRequest(TRACKED, '');
    expect(JSON.parse(post.mock.calls[0][2].body)).toMatchObject({ Status: 'Resolved', Updates: 'I’ve closed this request.', NotifiedVersion: '2560', NewReply: '' });
    await service.emailUpdate(TRACKED, 'Thanks');
    expect(mail.mock.calls[0][0].message.subject).toBe('[IT Support #42] Update: No picture');
    expect(mail.mock.calls[0][0].message.toRecipients[0].emailAddress.address).toBe('it@contoso.com');
    expect(mail.mock.calls[0][0].message.body.content).toContain('Alex Morgan has added an update');
    mail.mockClear();
    await service.emailUpdate(TRACKED, 'Sorted', true);
    expect(mail.mock.calls[0][0].message.subject).toBe('[IT Support #42] Closed: No picture');
    expect(mail.mock.calls[0][0].message.body.content).toContain('Resolved');
  });

  it('shows a Helpdesk reply as new even if the same person sent both', async () => {
    const fake = { getMyRequests: async (team: string) => team === 'it' ? [{ ...TRACKED, lastChangedByMe: true, newForUser: true }] : [] } as unknown as ISupportHubService;
    expect(await findUnread(fake, 'c')).toEqual(['it-42']);
  });

  it('corrects history times that SharePoint shifts by the site’s time zone', () => {
    const at = (VersionId: number, Created: string): { VersionId: number; Created: string } => ({ VersionId, Created });
    const times = (versions: { Created: string }[]): string[] => versions.map(x => x.Created.substring(0, 16));
    // A site set to US Pacific time, as seen on a real site: 23:20 came back as 07:20 the next day.
    expect(times(correctVersionDates([at(1536, '2026-12-27T08:42:10Z'), at(1024, '2026-12-27T07:20:30Z'), at(512, '2026-12-27T07:19:05Z')],
      { Created: '2026-12-26T23:19:05Z', Modified: '2026-12-27T00:42:10Z' }))).toEqual(['2026-12-27T00:42', '2026-12-26T23:20', '2026-12-26T23:19']);
    // A UK site: right in winter, an hour out in summer.
    expect(times(correctVersionDates([at(1024, '2026-06-30T23:00:00Z'), at(512, '2026-02-01T10:00:00Z')],
      { Created: '2026-02-01T10:00:00Z', Modified: '2026-07-01T00:00:00Z' }))).toEqual(['2026-07-01T00:00', '2026-02-01T10:00']);
    // The item was changed after its last version, so only the first version can be relied on.
    expect(times(correctVersionDates([at(1024, '2026-12-27T08:20:00Z'), at(512, '2026-12-27T08:00:00Z')],
      { Created: '2026-12-27T00:00:00Z', Modified: '2026-12-27T05:07:00Z' }))).toEqual(['2026-12-27T00:20', '2026-12-27T00:00']);
    expect(correctVersionDates([], { Created: '', Modified: '' })).toEqual([]);
  });

  it('puts right a last-seen time that was saved in the future', async () => {
    localStorage.setItem('support-hub-seen:d', JSON.stringify({ 'it-42': new Date(Date.now() + 8 * 3600000).toISOString() }));
    const reply: string = new Date(Date.now() + 5000).toISOString();
    const fake = { getMyRequests: async (team: string) => team === 'it' ? [{ ...TRACKED, modified: reply }] : [], getLatestTeamActivity: async () => reply } as unknown as ISupportHubService;
    expect(await findUnread(fake, 'd')).toEqual(['it-42']);
  });

  it('tidies attachment names', () => {
    expect(attachmentNames(['image.jpg', 'Image.jpg', 'a#b.txt'])).toEqual(['image.jpg', '2-Image.jpg', 'a_b.txt']);
  });

  it('only accepts https links', () => {
    expect(httpsUrl('https://example.com/login')).toBe('https://example.com/login');
    expect(httpsUrl('http://example.com')).toBe('');
    expect(httpsUrl('not a url')).toBe('');
  });

  it('reads the sites that are ready, with the first one first', () => {
    const sites = readSites((SITES[1] as { value: { Id: number }[] }).value, { it: 'it@contoso.com', siteTeam: 'site@contoso.com' });
    expect(sites.map(x => [x.key, x.name])).toEqual([['', 'Riverside'], ['hillside', 'Hillside House'], ['locked', 'Locked']]);
    expect(sites[1].teamEmails).toEqual({ it: 'hill@contoso.com', siteTeam: 'site@contoso.com' });
    expect(sites.map(x => x.sendFromTeam)).toEqual([true, false, true]);
    expect(readSites([], { it: 'a', siteTeam: 'b' })).toMatchObject([{ key: '', name: '', teamEmails: { it: 'a', siteTeam: 'b' } }]);
    expect(siteKey('  St. Mary’s / Lower School ')).toBe('st-mary-s-lower-school');
  });

  it('keeps each site’s requests in its own list, and only offers sites the user can use', async () => {
    const access = (Low: string): unknown => ({ EffectiveBasePermissions: { Low } });
    const { service, asked, posted, mails } = hub([
      ['Support Hub Settings', { value: EMAILS }], SITES,
      ['Lists/SupportHubRequests-hillside\')/items', { Id: 9, value: [{ Id: 9, Title: 'Hill' }] }], ['IT Support Requests\')/items', { Id: 9, value: [{ Id: 9, Title: 'River' }] }],
      ['Lists/SupportHubRequests-hillside\')?', access('1011028719')], ['IT Support Requests\')?', access('1011028719')], ['currentuser', { Id: 5 }]
    ]);
    expect((await service.getSettings()).sites).toHaveLength(3);
    // There is no list at all for the one called Locked, as far as this user can see.
    expect((await service.getMySites('it')).map(x => x.name)).toEqual(['Riverside', 'Hillside House']);
    expect((await service.getMyRequests('it')).map(x => [x.site, x.id, x.subject])).toEqual([['', 9, 'River'], ['hillside', 9, 'Hill']]);
    await service.saveRequest('it', { ...REQUEST, site: 'hillside', attachments: [] });
    expect(posted[0].url).toContain('/sites/SupportHub/_api/web/GetList(\'/sites/SupportHub/Lists/SupportHubRequests-hillside\')/items');
    await service.sendSupportRequest('it', { ...REQUEST, site: 'hillside' }, 9);
    expect(mails[0]).toMatchObject({ subject: '[IT Support Hillside House #9] No picture <b>', toRecipients: [{ emailAddress: { address: 'hill@contoso.com' } }] });
    expect((mails[0].body as { content: string }).content).toContain('SupportHubRequests-hillside/DispForm.aspx?ID=9');
    const checks: number = asked.filter(url => url.indexOf('EffectiveBasePermissions') !== -1).length;
    await service.getMySites('it');
    expect(asked.filter(url => url.indexOf('EffectiveBasePermissions') !== -1)).toHaveLength(checks);
  });

  it('does not mistake a problem with the sites list for having one site', async () => {
    const { service } = hub([['Support Hub Settings', { value: EMAILS }]]);
    expect((await service.getSettings()).sites).toHaveLength(1);
    await expect(setup({}, false).service.getSettings()).rejects.toThrow('403');
  });

  it('leaves out emails that have been turned off, unless it is the only record of a request', async () => {
    const { service, mails } = hub([['Support Hub Settings', { value: EMAILS }], ['SupportHubEmails', { value: [{ Title: 'New request', SendIt: 'No' }] }]]);
    await service.getSettings();
    expect(await service.sendSupportRequest('it', REQUEST, 7)).toBe(false);
    expect(mails).toHaveLength(0);
    expect(await service.sendSupportRequest('it', REQUEST)).toBe(true);
  });

  describe('emails', () => {
    const brand = { organisation: 'A & B', colour: '#03787c', textColour: '#ffffff' };
    const content: IEmailContent = {
      audience: 'person', tag: '[IT Support #42]', title: 'No {who} picture', id: 42, words: { who: '<Priya>', 'first name': 'Sam', team: 'IT Support' },
      quote: { by: 'Priya', at: 'today', text: 'Line 1\n<script>' }, details: { Status: 'Resolved', Location: '' }, link: 'https://contoso.sharepoint.com/?a=1&b=2'
    };

    it('uses the built-in wording for rows that are missing, and makes everything people type safe', () => {
      const { subject, html } = buildEmail('Resolved', [], content, brand);
      expect(subject).toBe('[IT Support #42] No {who} picture');
      expect(html).toContain('Your request is resolved');
      expect(html).toContain('Hi Sam,');
      expect(html).toContain('Line 1<br>&lt;script&gt;');
      expect(html).toContain('href="https://contoso.sharepoint.com/?a=1&amp;b=2"');
      expect(html).toContain('A &amp; B');
      // Words in brackets that someone typed are not filled in.
      expect(html).toContain('#42, No {who} picture');
      expect(html).not.toContain('Location');
      expect(html.indexOf(REPLY_ABOVE)).toBeGreaterThan(-1);
      expect(html).not.toMatch(/\{(logo|quote|details|button|footer|message|heading|about|team|reply line|organisation)\}/);
    });

    it('uses the wording and layout from the list', () => {
      const rows = [
        { Title: 'resolved ', EmailSubject: 'Sorted', Heading: 'Done by {who} {unknown}', Message: '', ButtonText: 'Look', Footer: '' },
        { Title: 'Layout', LayoutHtml: '<style>p{margin:0}</style><b>{heading}</b>{message}{quote}{button}' }
      ];
      const { subject, html } = buildEmail('Resolved', rows, content, brand);
      // The email replies flow needs both of these.
      expect(subject).toBe('[IT Support #42] Sorted - No {who} picture');
      expect(html).toContain(`<div>${REPLY_ABOVE}</div><style>p{margin:0}</style><b>Done by &lt;Priya&gt; {unknown}</b><table`);
      expect(html).toContain('>Look</a>');
      // A layout that would lose the message is ignored.
      expect(buildEmail('Resolved', [{ Title: 'Layout', LayoutHtml: 'Hello' }], content, brand).html).toContain('Line 1');
    });

    it('keeps the request number out of the subject of emails between staff', () => {
      const staff: IEmailContent = { ...content, audience: 'staff', tag: '[IT Support Hillside #42]' };
      expect(buildEmail('You were mentioned', [], staff, brand).subject).toBe('You were mentioned: IT Support Hillside request 42, No {who} picture');
      const { subject, html } = buildEmail('Assigned to you', [{ Title: 'Assigned to you', EmailSubject: '[{team} #{number}] {title}' }], staff, brand);
      expect(subject).not.toContain('#');
      expect(html).not.toContain(REPLY_ABOVE);
    });
  });
});
