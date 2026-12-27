jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }));
import type { IServiceContext } from './SupportHubService';
import { findArticles, readArticles, samePage, shorten, type IArea, type IArticle } from './IKnowledgeService';
import { KnowledgeAdminService, withTitle } from './KnowledgeAdminService';
import { readStatus } from './KnowledgeService';

const SITE: string = 'https://contoso.sharepoint.com/sites/KnowledgeBase';
interface ISent { url: string; body: Record<string, unknown>; headers: Record<string, string> }
type Answer = [string, unknown | ((url: string) => unknown)];

/** Answers with the first match. A number is an error, and anything not listed isn't found. */
function setup(answers: Answer[], mailFails: boolean = false): { service: KnowledgeAdminService; sent: ISent[]; mails: Record<string, unknown>[] } {
  const sent: ISent[] = [];
  const mails: Record<string, unknown>[] = [];
  const reply = async (address: string): Promise<unknown> => {
    const url: string = decodeURIComponent(address);
    const match = answers.filter(([part]) => url.indexOf(part) !== -1)[0];
    const body: unknown = match ? typeof match[1] === 'function' ? (match[1] as (url: string) => unknown)(url) : match[1] : 404;
    return typeof body === 'number'
      ? { ok: false, status: body, statusText: '', text: async () => JSON.stringify({ error: { message: 'Reason' } }), json: async () => ({}) }
      : { ok: true, status: 200, text: async () => JSON.stringify(body), json: async () => body };
  };
  const context = {
    pageContext: { web: { absoluteUrl: SITE }, user: { displayName: 'Alex Morgan', loginName: 'x' } },
    spHttpClient: {
      get: (url: string) => reply(url),
      post: (url: string, _: unknown, { body, headers = {} }: { body?: string; headers?: Record<string, string> }) => {
        sent.push({ url: decodeURIComponent(url), body: body ? JSON.parse(body) : {}, headers });
        return reply(`POST ${url}`);
      }
    },
    msGraphClientFactory: { getClient: async () => ({ api: () => ({ post: async ({ message }: { message: Record<string, unknown> }) => {
      if (mailFails) { throw new Error('refused'); }
      mails.push(message);
    } }) }) }
  };
  return { service: new KnowledgeAdminService(context as unknown as IServiceContext), sent, mails };
}

const ROW = { Id: 1, Title: 'IT help', SiteUrl: `${SITE}-it-help`, SetUpAs: 'IT help', Audience: 'Everyone', Team: 'IT Support' };
const INTERNAL = { Id: 2, Title: 'Internal IT', SiteUrl: `${SITE}-internal-it`, SetUpAs: 'Internal IT', Audience: 'Only chosen people' };
const pages = (low: number, moderation: boolean = true): unknown => ({ EffectiveBasePermissions: { Low: String(low) }, EnableModeration: moderation });
const READ: number = 0x1;
const APPROVE: number = 0x1 | 0x2 | 0x4 | 0x10;
const page = (id: number, more: Record<string, unknown> = {}): Record<string, unknown> => ({
  Id: id, Title: `Article ${id}`, FileRef: `/sites/KnowledgeBase-it-help/SitePages/Article-${id}.aspx`, FileLeafRef: `Article-${id}.aspx`, Created: '2026-01-01T00:00:00Z', Modified: '2026-01-02T00:00:00Z',
  EditorId: 7, Editor: { Title: 'Sam Reid' }, OData__UIVersionString: '1.0', OData__ModerationStatus: 0, ...more
});
const WAITING = page(3, { OData__UIVersionString: '0.2', OData__ModerationStatus: 2 });
const LOOK: Answer = ['KnowledgeSettings', { value: [] }];

const article = (id: number, title: string, more: Partial<IArticle> = {}): IArticle => ({
  id, area: 'it', title, summary: '', description: more.summary || '', pageUrl: '', keywords: '', topicId: 0, topic: '', featured: false, url: `https://contoso/${id}`, path: '', created: '', modified: '', editor: '', editorId: 0, version: '1.0',
  status: 'Published', published: true, ...more
});

describe('findArticles', () => {
  const all: IArticle[] = [
    article(1, 'Connect a laptop to the Wi-Fi', { keywords: 'wireless internet', topic: 'Wi-Fi and internet' }), article(2, 'Add a printer', { topic: 'Printing and scanning' }),
    article(3, 'Reset your password', { summary: 'If you can’t sign in' }), article(4, 'The projector has no picture', { topic: 'Classroom equipment', keywords: 'HDMI screen' })
  ];
  const ids = (text: string, suggest?: boolean): number[] => findArticles(all, text, suggest).map(a => a.id);

  it('finds them however people write', () => {
    expect(ids('wifi')).toEqual([1]);
    expect(ids('WI-FI')).toEqual([1]);
    expect(ids('pass')).toEqual([3]);
    expect(ids('passwords')).toEqual([3]);
    expect(ids('printing')).toEqual([2]);
    expect(ids('my laptop won’t connect')).toEqual([1]);
    expect(ids('hdmi')).toEqual([4]);
    expect(ids('')).toEqual([]);
    expect(ids('zebra')).toEqual([]);
  });

  it('only suggests ones that fit', () => {
    expect(ids('No picture on the projector', true)).toEqual([4]);
    expect(ids('It is not working', true)).toEqual([]);
    expect(ids('Chair is broken', true)).toEqual([]);
  });
});

it('reads links and pages safely', () => {
  expect(readArticles('[{"title":"A","url":"https://x/a"},{"title":"B","url":"javascript:alert(1)"}]')).toEqual([{ title: 'A', url: 'https://x/a' }]);
  expect(readArticles('not json')).toEqual([]);
  expect(samePage('https://x/My%20Page.aspx', 'https://X/my page.aspx')).toBe(true);
  expect(JSON.parse(withTitle('[{"properties":{"title":"Template","authors":[1]}}]', 'New'))[0].properties).toEqual({ title: 'New', authors: [], authorByline: [] });
  expect(withTitle('oops', 'New')).toBe('oops');
  expect([readStatus('1.0', undefined), readStatus('1.1', undefined), readStatus('0.1', 0), readStatus('0.1', 1), readStatus('0.1', 2), readStatus('0.1', 3)])
    .toEqual(['Published', 'Draft', 'Published', 'Sent back', 'Waiting for approval', 'Draft']);
});

it('shortens SharePoint’s own descriptions', () => {
  expect(shorten('We are aware of issues with Printing. Here is a KB guide for how to fix it. What you’ll see The message or what u...')).toBe('We are aware of issues with Printing.');
  expect(shorten('No. This one is about scanning.')).toBe('No. This one is about scanning.');
  expect(shorten(`${'word '.repeat(60)}`)).toMatch(/^(word ){21}word…$/);
  expect(shorten('')).toBe('');
});

describe('KnowledgeAdminService', () => {
  it('only shows areas this person can open, and treats a mistyped audience as private', async () => {
    const { service } = setup([
      ['Lists/KnowledgeAreas', { value: [ROW, INTERNAL, { ...ROW, Id: 3, SiteUrl: `${SITE}-hr`, SetUpAs: 'HR', Audience: 'Evryone' }, { ...ROW, Id: 4, SiteUrl: 'https://evil.example/x' }, { Id: 5, Title: 'Not yet' }] }],
      ['internal-it', 403], ['SitePages', pages(READ)]
    ]);
    const areas: IArea[] = await service.getAreas();
    expect(areas.map(a => [a.key, a.internal, a.canWrite, a.canApprove, a.canManage, a.team])).toEqual([
      ['KnowledgeBase-it-help', false, false, false, false, 'it'], ['KnowledgeBase-hr', true, false, false, false, 'it']
    ]);
  });

  it('says so when SharePoint can’t be reached, rather than showing nothing', async () => {
    const { service } = setup([['Lists/KnowledgeAreas', { value: [ROW] }], ['SitePages', 503]]);
    await expect(service.getAreas()).rejects.toThrow('503');
  });

  const area = async (service: KnowledgeAdminService): Promise<IArea> => (await service.getAreas())[0];

  it('leaves out templates and the home page, and knows what readers can see', async () => {
    const { service } = setup([['Lists/KnowledgeAreas', { value: [ROW] }], ['/items?', { value: [
      page(1, { FileRef: '/sites/KnowledgeBase-it-help/SitePages/Templates/How-to.aspx' }), page(2, { FileLeafRef: 'Home.aspx' }), WAITING, page(4, { OData__UIVersionString: '2.1', OData__ModerationStatus: 3 })
    ] }], ['SitePages', pages(APPROVE)]]);
    expect((await service.getArticles(await area(service)))[0]).toMatchObject({
      url: `${SITE}/SitePages/Help.aspx?area=KnowledgeBase-it-help&article=3`, pageUrl: `${SITE}-it-help/SitePages/Article-3.aspx`
    });
    expect((await service.getArticles(await area(service))).map(a => [a.id, a.status, a.published])).toEqual([[3, 'Waiting for approval', false], [4, 'Draft', true]]);
    expect(await service.getTemplates(await area(service))).toEqual([{ id: 1, name: 'Article 1' }]);
  });

  const approval = (me: number, log: unknown[] = [], waiting: unknown = WAITING): Answer[] => [
    ['Lists/KnowledgeAreas', { value: [ROW] }], LOOK, ['POST', {}], ['currentuser?$select=Id', { Id: me }], ['currentuser?$select=Email', { Email: 'sam@contoso.com' }],
    ['ArticleLog', { value: log }], ['Approvers', { value: [{ Title: 'Sam', Email: 'sam@contoso.com', LoginName: 's' }, { Title: 'Priya', Email: 'priya@contoso.com', LoginName: 'p' }] }],
    ['getuserbyid', { Email: 'writer@contoso.com' }], ['/items?', { value: [waiting] }], ['SitePages', pages(APPROVE)]
  ];
  const to = (mail: Record<string, unknown>): string[] => (mail.toRecipients as { emailAddress: { address: string } }[]).map(r => r.emailAddress.address);

  it('tells the approvers once, whoever opens it', async () => {
    const { service, sent, mails } = setup(approval(7));
    const it1: IArea = await area(service);
    const [waiting] = await service.getArticles(it1);
    await Promise.all([service.tellApprovers(it1, waiting), service.tellApprovers(it1, waiting)]);
    // Not to the person who sent it.
    expect(mails.map(to)).toEqual([['priya@contoso.com']]);
    expect(mails[0].subject).toBe('Article to approve: Article 3');
    expect(sent.filter(s => s.url.indexOf('ArticleLog') !== -1).map(s => s.body)).toEqual([{ Title: 'Article 3', PageId: 3, PageVersion: '0.2', Decision: 'Sent', Remark: '' }]);

    const other = setup(approval(8));
    await other.service.tellApprovers(it1, waiting);
    const again = setup(approval(7, [{ PageId: 3, PageVersion: '0.2', Decision: 'Sent' }]));
    await again.service.tellApprovers(it1, waiting);
    expect(other.mails.concat(again.mails)).toEqual([]);
  });

  it('approves or sends back exactly what was read, and tells the writer', async () => {
    const log = [{ PageId: 3, PageVersion: '0.2', Decision: 'Sent', Author: { Title: 'Jo', EMail: 'jo@contoso.com' } }];
    const { service, sent, mails } = setup(approval(9, log));
    const it1: IArea = await area(service);
    const [waiting] = await service.getArticles(it1);
    expect(await service.approve(it1, waiting, '')).toBeUndefined();
    expect(sent[0].url).toContain("GetFileByServerRelativePath(decodedurl=@path)/approve(comment=@comment)?@path='/sites/KnowledgeBase-it-help/SitePages/Article-3.aspx'&@comment=''");
    expect(await service.sendBack(it1, waiting, 'It’s Sam\'s {old} step')).toBeUndefined();
    expect(sent[2].url).toContain("/deny(comment=@comment)?@path='/sites/KnowledgeBase-it-help/SitePages/Article-3.aspx'&@comment='It’s Sam''s {old} step'");
    expect(mails.map(m => [to(m)[0], m.subject])).toEqual([['jo@contoso.com', 'Approved: Article 3'], ['jo@contoso.com', 'Needs changes: Article 3']]);
    expect((mails[1].body as { content: string }).content).toContain('Sam&#39;s {old} step');
  });

  it('won’t approve something that changed after it was read', async () => {
    const answers = approval(9);
    const { service, sent } = setup(answers);
    const it1: IArea = await area(service);
    const [waiting] = await service.getArticles(it1);
    answers.filter(a => a[0] === '/items?')[0][1] = { value: [{ ...WAITING, OData__UIVersionString: '0.3' }] };
    await expect(service.approve(it1, waiting, '')).rejects.toThrow('changed');
    expect(sent).toEqual([]);
  });

  it('doesn’t look as if an approval failed when only the email did', async () => {
    const { service } = setup(approval(9), true);
    const it1: IArea = await area(service);
    expect(await service.approve(it1, (await service.getArticles(it1))[0], '')).toContain('That was saved');
  });

  it('makes an article from a template', async () => {
    const { service, sent } = setup([
      ['Lists/KnowledgeAreas', { value: [ROW] }], ['POST https://contoso.sharepoint.com/sites/KnowledgeBase-it-help/_api/sitepages/pages(9)', {}], ['POST', { Id: 9 }],
      ['sitepages/pages(1)', { CanvasContent1: '[1]', LayoutWebpartsContent: '[{"properties":{"title":"How to"}}]' }], ['sitepages/pages(9)', { AbsoluteUrl: 'https://x/New.aspx' }], ['SitePages', pages(APPROVE)]
    ]);
    expect(await service.createArticle(await area(service), { title: 'Add a printer', topicId: 4, templateId: 1 })).toBe('https://x/New.aspx?Mode=Edit');
    expect(sent[1].body).toEqual({ Title: 'Add a printer', CanvasContent1: '[1]', LayoutWebpartsContent: '[{"properties":{"title":"Add a printer","authorByline":[],"authors":[]}}]' });
    expect(sent[2]).toMatchObject({ body: { KbTopicId: 4 }, headers: { 'X-HTTP-Method': 'MERGE' } });
  });

  it('uses its own look without the Support Hub, or if it can’t be reached', async () => {
    const { service } = setup([['KnowledgeSettings', { value: [{ Title: 'HubUrl', SettingValue: 'https://contoso.sharepoint.com/sites/SupportHub' }, { Title: 'AccentColour', SettingValue: '#123456' }] }]]);
    expect(await service.hub.getSettings()).toMatchObject({ organisationName: 'Knowledge Base', accentColour: '#123456' });
  });
});
