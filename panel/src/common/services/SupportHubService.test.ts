jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }), { virtual: true });

import { DEFAULT_SETTINGS, matchesFilter, type ISupportHubService, type ITrackedRequest } from './ISupportHubService';
import { findUnread, markSeen } from './unread';
import { contrast, createHubTheme } from '../theme';
import { attachmentNames, correctVersionDates, emailBody, httpsUrl, SupportHubService, type IServiceContext } from './SupportHubService';

const REQUEST = {
  name: 'Alex Morgan', email: 'alex@contoso.com', location: 'Room 12', category: 'Audio Visual', equipment: 'Projector',
  priority: 'High', subject: 'No picture <b>', description: 'Blank since 9am',
  attachments: [{ name: 'photo.jpg', contentType: 'image/jpeg', size: 3, content: 'QUJD' }]
};

const TRACKED: ITrackedRequest = {
  team: 'it', id: 42, subject: 'No picture', status: 'In progress', created: '2026-01-01T00:00:00Z', modified: '2026-01-01T00:00:00Z',
  location: 'Room 12', category: 'Audio Visual', equipment: 'Projector', description: 'Blank', lastChangedByMe: false
};

function setup(body: unknown, ok: boolean = true): { service: SupportHubService; get: jest.Mock; post: jest.Mock; mail: jest.Mock; api: jest.Mock } {
  const response = { ok, status: ok ? 200 : 403, statusText: ok ? 'OK' : 'Forbidden', json: async () => body };
  const get = jest.fn().mockResolvedValue(response);
  const post = jest.fn().mockResolvedValue(response);
  const mail = jest.fn().mockResolvedValue(undefined);
  const api = jest.fn(() => ({ post: mail }));
  const context = {
    spHttpClient: { get, post },
    msGraphClientFactory: { getClient: async () => ({ api }) },
    pageContext: { web: { absoluteUrl: 'https://contoso.sharepoint.com/sites/other' } }
  } as unknown as IServiceContext;
  return { service: new SupportHubService(context), get, post, mail, api };
}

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
    const { service, mail, api, post } = setup({});
    await service.sendSupportRequest('it', REQUEST, 'it@contoso.com');
    expect(api).toHaveBeenCalledWith('/me/sendMail');
    expect(post).not.toHaveBeenCalled();
    const { message } = mail.mock.calls[0][0];
    expect(message.toRecipients[0].emailAddress.address).toBe('it@contoso.com');
    expect(message.subject).toBe('[IT Support] No picture <b> - Room 12');
    expect(message.body.contentType).toBe('Text');
    ['Alex Morgan (alex@contoso.com)', 'Room 12', 'Audio Visual', 'Projector', 'High', 'Blank since 9am', 'photo.jpg']
      .forEach(answer => expect(message.body.content).toContain(answer));
    expect(message.attachments).toEqual([
      { '@odata.type': '#microsoft.graph.fileAttachment', name: 'photo.jpg', contentType: 'image/jpeg', contentBytes: 'QUJD' }
    ]);
  });

  it('leaves out the equipment line for other categories', () => {
    expect(emailBody({ ...REQUEST, category: 'PC' })).not.toContain('Projector');
  });

  it('does not send an email without an address', async () => {
    const { service, mail } = setup({});
    await expect(service.sendSupportRequest('it', REQUEST, '')).rejects.toThrow();
    expect(mail).not.toHaveBeenCalled();
  });

  it('reports a refusal from SharePoint', async () => {
    await expect(setup({}, false).service.addUpdate(TRACKED, 'x')).rejects.toThrow('403');
  });

  it('tracks requests unless told not to', async () => {
    expect((await setup({ value: [] }).service.getSettings()).trackRequests).toBe(true);
  });

  it('saves a tracked request with its attachments, and links to it in the email', async () => {
    const { service, post, mail } = setup({ Id: 42 });
    expect(await service.saveRequest('it', REQUEST)).toEqual({ id: 42, attachmentsSaved: true });
    expect(JSON.parse(post.mock.calls[0][2].body)).toMatchObject({ Title: 'No picture <b>', Location: 'Room 12', Equipment: 'Projector' });
    expect(post.mock.calls[1][0]).toContain("/items(42)/AttachmentFiles/add(FileName='photo.jpg')");
    expect(Array.from(new Uint8Array(post.mock.calls[1][2].body))).toEqual([65, 66, 67]);
    await service.sendSupportRequest('it', REQUEST, 'it@contoso.com', 42);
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
    await service.emailUpdate(TRACKED, 'Thanks', 'it@contoso.com');
    const { message } = mail.mock.calls[0][0];
    expect(message.toRecipients[0].emailAddress.address).toBe('it@contoso.com');
    expect(message.subject).toBe('[IT Support #42] Update: No picture');
    expect(message.body.content).toContain('Thanks');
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
      { Title: 'SiteTeamSiteUrl', SettingValue: 'https://elsewhere.example.com/sites/Premises' }
    ] });
    await service.getSettings();
    await service.getMyRequests('it');
    expect(get.mock.calls[1][0]).toContain('https://contoso.sharepoint.com/sites/IT/_api/web/currentuser');
    expect(get.mock.calls[2][0]).toContain('https://contoso.sharepoint.com/sites/IT/_api/web/lists/');
    await service.sendSupportRequest('it', REQUEST, 'it@contoso.com', 7);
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
    const { service, get, post, mail } = setup({ Id: 7, value: [] });
    await service.saveRequest('siteTeam', { ...REQUEST, category: 'Repairs', equipment: '', attachments: [] });
    expect(decodeURIComponent(post.mock.calls[0][0])).toContain("getByTitle('Site Team Requests')");
    expect(JSON.parse(post.mock.calls[0][2].body)).not.toHaveProperty('Equipment');
    await service.getMyRequests('siteTeam');
    expect(decodeURIComponent(get.mock.calls[1][0])).toContain("getByTitle('Site Team Requests')");
    expect(get.mock.calls[1][0]).not.toContain('Equipment');
    await service.sendSupportRequest('siteTeam', REQUEST, 'site@contoso.com', 7);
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
      { Id: 1, Title: 'SiteTeamName', SettingValue: 'Premises' }, { Id: 2, Title: 'AccentColour', SettingValue: 'red' }
    ] });
    const settings = await service.getSettings();
    expect(settings.teams.siteTeam.sentenceName).toBe('Premises');
    expect(settings.teams.it.sentenceName).toBe('IT');
    expect(settings.accentColour).toBe('');
    await service.sendSupportRequest('siteTeam', REQUEST, 'site@contoso.com', 7);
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
    const { service, post, mail } = setup({ OData__UIVersionString: '4.0' });
    await service.closeRequest(TRACKED, '');
    expect(JSON.parse(post.mock.calls[0][2].body)).toMatchObject({ Status: 'Resolved', Updates: 'I’ve closed this request.', NotifiedVersion: '2560', NewReply: '' });
    await service.emailUpdate(TRACKED, 'Sorted', 'it@contoso.com', true);
    expect(mail.mock.calls[0][0].message.subject).toBe('[IT Support #42] Closed: No picture');
    expect(mail.mock.calls[0][0].message.body.content).toContain('Status: Resolved');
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
});
