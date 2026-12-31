/** @jest-environment jsdom */
import { ago, describeHelped, firstPicture, pickRequest, shortText } from './cards';
import type { ITrackedRequest } from './ISupportHubService';
import { describeTime, sortServices, typicalTime, type IService } from './serviceStatus';

const NOW: number = new Date('2026-06-10T12:00:00').getTime();
const before = (hours: number): string => new Date(NOW - hours * 3600000).toISOString();
const request = (id: number, status: string, hours: number, more: Partial<ITrackedRequest> = {}): ITrackedRequest => ({
  team: 'it', site: '', id, subject: `R${id}`, status, created: before(500), modified: before(hours), location: '', category: '', equipment: '', description: '', cc: [], raisedBy: '', lastChangedByMe: false, ...more
});

it('shows the most important request', () => {
  const progress = request(1, 'In progress', 1), waiting = request(2, 'Waiting for reply', 30), fixed = request(3, 'Resolved', 20), old = request(4, 'Resolved', 24 * 9), mine = request(5, 'Resolved', 2, { lastChangedByMe: true });
  const pick = (requests: ITrackedRequest[], unread: string[] = []): unknown[] => { const { moment, request: r, otherOpen } = pickRequest(requests, unread, NOW); return [moment, r?.id, otherOpen]; };
  expect(pick([progress, waiting, fixed], ['it-3'])).toEqual(['news', 3, 2]);
  expect(pick([progress, waiting, fixed])).toEqual(['waiting', 2, 1]);
  expect(pick([progress, fixed])).toEqual(['open', 1, 0]);
  expect(pick([fixed, old, mine])).toEqual(['fixed', 3, 0]);
  expect(pick([old, mine])).toEqual(['none', undefined, 0]);
  // The same number in the other team's list isn't the same request.
  expect(pick([progress], ['siteTeam-1'])).toEqual(['open', 1, 0]);
});

it('says when things happened', () => {
  expect([0.01, 0.5, 1, 5, 14, 60].map(h => ago(before(h), NOW))).toEqual(['just now', '30 minutes ago', '1 hour ago', '5 hours ago', 'yesterday', '2 days ago']);
  expect(shortText('one two three', 9)).toBe('one two…');
  expect(shortText(' one \n two ', 9)).toBe('one two');
});

it('only claims what the figures show', () => {
  const answered = (hours: number[]): { created: string; answered: string }[] => hours.map(h => ({ created: before(h), answered: before(0) }));
  expect(typicalTime(answered([1, 1, 1]))).toBeUndefined();
  const time = typicalTime(answered([1, 1, 1, 1, 2, 2, 2, 3, 40, 90]));
  // Three out of four, so not the average that two slow ones would spoil, nor the fastest.
  expect(time).toEqual({ hours: 3, count: 10 });
  expect(describeTime(time)).toBe('within 3 hours');
  expect([0.2, 20, 30, 200].map(hours => describeTime({ hours, count: 10 }))).toEqual(['within an hour', 'within a day', 'within 2 days', '']);
  expect(describeTime({ hours: 1, count: 9 })).toBe('');
  expect([[18, 2], [4, 0], [3, 7]].map(([yes, no]) => describeHelped({ yes, no }))).toEqual(['18 of 20 people said this helped', '', '']);
});

it('puts problems first', () => {
  const service = (name: string, state: IService['state']): IService => ({ id: 1, name, state, headline: '', message: '', changed: '' });
  expect(sortServices([service('A', 'Working'), service('B', 'Planned'), service('C', 'Problem'), service('D', 'Working')]).map(s => s.name)).toEqual(['C', 'B', 'A', 'D']);
});

it('finds the first picture without running anything', () => {
  const site: string = 'https://contoso.sharepoint.com/sites/a';
  const text = (innerHTML: string, zoneIndex: number): unknown => ({ controlType: 4, innerHTML, position: { zoneIndex } });
  const picture = (zoneIndex: number): unknown => ({ controlType: 3, webPartId: 'd1d91016-032f-456d-98a4-721247c305e8', position: { zoneIndex }, webPartData: { serverProcessedContent: { imageSources: { imageSource: '/b.png' } } } });
  expect(firstPicture(JSON.stringify([picture(2), text('<p>x</p><div data-imageurl="/a.png"></div>', 1)]), site)).toBe('https://contoso.sharepoint.com/a.png');
  expect(firstPicture(JSON.stringify([text('<img src="javascript:alert(1)">', 1), picture(2)]), site)).toBe('https://contoso.sharepoint.com/b.png');
  expect(firstPicture('broken', site)).toBe('');
});
