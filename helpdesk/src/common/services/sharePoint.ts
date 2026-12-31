import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import type { IServiceContext } from './SupportHubService';

/** Text inside an address that SharePoint reads as a value. */
export const quoted = (text: string): string => encodeURIComponent(`'${text.replace(/'/g, "''")}'`);

/** Reads and writes lists on any site, with SharePoint's own reason if it says no. */
export class SharePointClient {
  public constructor(protected readonly _context: IServiceContext) {}

  /** By address, which stays the same if someone renames the list. */
  protected _list(siteUrl: string, path: string): string {
    return `${siteUrl}/_api/web/GetList('${encodeURI(`${new URL(siteUrl).pathname.replace(/\/$/, '')}/${path}`)}')`;
  }

  protected async _get<T>(url: string): Promise<T> {
    return this._read<T>(await this._context.spHttpClient.get(url, SPHttpClient.configurations.v1));
  }

  protected async _post<T = void>(url: string, body?: unknown, headers?: Record<string, string>): Promise<T> {
    const response: SPHttpClientResponse = await this._context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      ...(headers && { headers }), ...(body !== undefined && { body: JSON.stringify(body) })
    });
    return this._read<T>(response);
  }

  protected _merge(url: string, fields: Record<string, unknown>): Promise<void> {
    return this._post(url, fields, { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' });
  }

  protected async _read<T>(response: SPHttpClientResponse): Promise<T> {
    const text: string = await response.text();
    let data: { 'odata.error'?: { message?: { value?: string } }; error?: { message?: string | { value?: string } } } | undefined;
    try { data = text ? JSON.parse(text) : undefined; } catch { data = undefined; }
    if (!response.ok) {
      const message = data?.['odata.error']?.message || data?.error?.message;
      const reason: string = (typeof message === 'string' ? message : message?.value) || '';
      throw new Error(`SharePoint returned ${response.status} ${response.statusText}${reason && `: ${reason}`}`);
    }
    return data as T;
  }
}
