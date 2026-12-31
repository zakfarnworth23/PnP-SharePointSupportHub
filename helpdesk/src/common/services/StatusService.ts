import type { SPHttpClientResponse } from '@microsoft/sp-http';
import { SPHttpClient } from '@microsoft/sp-http';
import type { TeamKey } from './ISupportHubService';
import { SERVICE_STATES, sortServices, type IService, type IStatusService, type ITypicalTime, type ServiceState } from './serviceStatus';
import { SharePointClient } from './sharePoint';
import { DEFAULT_SITE_URL, type IServiceContext } from './SupportHubService';

const STATUS_PATH: string = 'Lists/SupportHubStatus';
const FIGURES_PATH: string = 'Lists/SupportHubFigures';
const CAN_EDIT: number = 0x4;

/** The two lists that the intranet cards' installer adds to the Support Hub site. */
export class StatusService extends SharePointClient implements IStatusService {
  private readonly _siteUrl: string;

  public constructor(context: IServiceContext, siteUrl?: string) {
    super(context);
    this._siteUrl = new URL(siteUrl || DEFAULT_SITE_URL, context.pageContext.web.absoluteUrl).href.replace(/\/+$/, '');
  }

  public async getServices(): Promise<IService[]> {
    const rows = await this._rows<{ Id: number; Title?: string; State?: string; Headline?: string; Message?: string; Modified: string }>(
      STATUS_PATH, 'Id,Title,State,Headline,Message,Modified,SortOrder&$orderby=SortOrder,Id');
    return sortServices(rows.filter(row => row.Title).map(row => ({
      id: row.Id, name: row.Title!, state: SERVICE_STATES.filter(state => state === row.State)[0] || 'Working',
      headline: (row.Headline || '').trim(), message: (row.Message || '').trim(), changed: row.Modified
    })));
  }

  public async canEdit(): Promise<boolean> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.get(
      `${this._list(this._siteUrl, STATUS_PATH)}?$select=EffectiveBasePermissions`, SPHttpClient.configurations.v1);
    if (response.status === 403 || response.status === 404) {
      return false;
    }
    const list = await this._read<{ EffectiveBasePermissions: { Low: string } }>(response);
    return (Number(list.EffectiveBasePermissions.Low) & CAN_EDIT) !== 0;
  }

  public async save({ id, state, headline, message }: IService): Promise<void> {
    const working: boolean = (state as ServiceState) === 'Working';
    await this._merge(`${this._list(this._siteUrl, STATUS_PATH)}/items(${id})`, { State: state, Headline: working ? '' : headline.trim(), Message: working ? '' : message.trim() });
  }

  public async add(name: string): Promise<void> {
    await this._post(`${this._list(this._siteUrl, STATUS_PATH)}/items`, { Title: name.trim(), State: 'Working', SortOrder: 100 });
  }

  public async remove(service: IService): Promise<void> {
    // To the recycle bin, in case it was a mistake.
    await this._post(`${this._list(this._siteUrl, STATUS_PATH)}/items(${service.id})/recycle`);
  }

  public async getTypicalTimes(): Promise<Partial<Record<TeamKey, ITypicalTime>>> {
    const rows = await this._rows<{ Title?: string; Hours?: number; Requests?: number }>(FIGURES_PATH, 'Title,Hours,Requests');
    const times: Partial<Record<TeamKey, ITypicalTime>> = {};
    rows.forEach(row => {
      if ((row.Title === 'it' || row.Title === 'siteTeam') && typeof row.Hours === 'number') { times[row.Title] = { hours: row.Hours, count: row.Requests || 0 }; }
    });
    return times;
  }

  public async saveTypicalTime(team: TeamKey, { hours, count }: ITypicalTime): Promise<void> {
    const list: string = this._list(this._siteUrl, FIGURES_PATH);
    const row = (await this._rows<{ Id: number; Title?: string }>(FIGURES_PATH, 'Id,Title')).filter(r => r.Title === team)[0];
    await (row ? this._merge(`${list}/items(${row.Id})`, { Hours: hours, Requests: count }) : this._post(`${list}/items`, { Title: team, Hours: hours, Requests: count }));
  }

  /** Nothing if the list isn't there. */
  private async _rows<T>(path: string, select: string): Promise<T[]> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.get(`${this._list(this._siteUrl, path)}/items?$select=${select}&$top=200`, SPHttpClient.configurations.v1);
    return response.status === 404 ? [] : (await this._read<{ value: T[] }>(response)).value;
  }
}
