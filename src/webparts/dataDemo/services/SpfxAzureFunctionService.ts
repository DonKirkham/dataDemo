// ABOUTME: SPFx + Azure Function: list CRUD through the elevated Azure Functions API at /api/domain.
// ABOUTME: Uses the anonymous HttpClient; the API allow-lists the browser's Origin header, so no token.

import { HttpClient, HttpClientResponse, IHttpClientOptions } from '@microsoft/sp-http';
import { IEventItem } from '../models/IEventItem';
import { ISpService, IListIdentifier } from '../models/ISpService';

// The same field set the SharePoint services request, so the table renders
// identically regardless of which endpoint produced the rows.
const READ_SELECT = [
  'Id', 'Title', 'Session', 'SessionDate', 'SessionType', 'EventSite', 'SessionLink',
  'Speaker/Id', 'Speaker/Title', 'Speaker/EMail'
].join(',');

const JSON_HEADERS = { 'content-type': 'application/json' };

// SharePoint compares dates in UTC; anchor "today" at local midnight, then convert.
function startOfTodayIso(): string {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate()).toISOString();
}

// Shape an IEventItem into the SharePoint write payload the API forwards (lookup as SpeakerId[]).
function toWritePayload(item: IEventItem): Record<string, unknown> {
  const payload: Record<string, unknown> = { Title: item.Title };
  if (item.Session !== undefined) payload.Session = item.Session;
  if (item.SessionDate !== undefined) payload.SessionDate = item.SessionDate;
  if (item.SessionType !== undefined) payload.SessionType = item.SessionType;
  if (item.EventSite !== undefined) {
    payload.EventSite = item.EventSite?.Url
      ? { Url: item.EventSite.Url, Description: item.EventSite.Description ?? item.EventSite.Url }
      : null;
  }
  if (item.Speaker !== undefined) {
    payload.SpeakerId = item.Speaker.map((s) => s.Id).filter((id) => id > 0);
  }
  return payload;
}

export class SpfxAzureFunctionService implements ISpService {
  constructor(
    private readonly httpClient: HttpClient,
    private readonly apiBaseUrl: string,
    private readonly siteUrl: string
  ) {}

  private send(url: string, options: IHttpClientOptions): Promise<HttpClientResponse> {
    return this.httpClient.fetch(url, HttpClient.configurations.v1, options);
  }

  private endpoint(itemId?: number): string {
    const base = `${this.apiBaseUrl.replace(/\/$/, '')}/api/domain`;
    return itemId === undefined ? base : `${base}/${itemId}`;
  }

  // siteUrl/listTitle ride in the query string for GET/DELETE (no body) and in
  // the JSON body for POST/PATCH. The API's resolveTarget accepts either.
  private targetQuery(list: IListIdentifier): string {
    return `siteUrl=${encodeURIComponent(this.siteUrl)}&listTitle=${encodeURIComponent(list.title)}`;
  }

  // The API wraps failures as { error: string }; surface that when present.
  private async errorMessage(response: HttpClientResponse, fallback: string): Promise<string> {
    try {
      const body = await response.json();
      return body?.error ?? fallback;
    } catch {
      return fallback;
    }
  }

  public async getItems(list: IListIdentifier): Promise<IEventItem[]> {
    const filter = encodeURIComponent(`SessionDate ge datetime'${startOfTodayIso()}'`);
    const url = `${this.endpoint()}?${this.targetQuery(list)}`
      + `&$select=${encodeURIComponent(READ_SELECT)}`
      + `&$expand=Speaker`
      + `&$filter=${filter}`
      + `&$orderby=${encodeURIComponent('SessionDate asc')}`;

    const response = await this.send(url, { method: 'GET' });
    if (!response.ok) {
      throw new Error(await this.errorMessage(response, `Failed to get items: ${response.statusText}`));
    }

    // Read responses are shaped { mode, operation: 'read', item: <array> }.
    const body = await response.json();
    return (body.item ?? []) as IEventItem[];
  }

  public async createItem(list: IListIdentifier, item: IEventItem): Promise<IEventItem> {
    const response = await this.send(this.endpoint(), {
      method: 'POST',
      headers: JSON_HEADERS,
      body: JSON.stringify({ siteUrl: this.siteUrl, listTitle: list.title, fields: toWritePayload(item) })
    });
    if (!response.ok) {
      throw new Error(await this.errorMessage(response, `Failed to create item: ${response.statusText}`));
    }

    const body = await response.json();
    return body.item as IEventItem;
  }

  public async updateItem(list: IListIdentifier, itemId: number, item: IEventItem): Promise<IEventItem> {
    const response = await this.send(this.endpoint(itemId), {
      method: 'PATCH',
      headers: JSON_HEADERS,
      body: JSON.stringify({ siteUrl: this.siteUrl, listTitle: list.title, fields: toWritePayload(item) })
    });
    if (!response.ok) {
      throw new Error(await this.errorMessage(response, `Failed to update item ${itemId}: ${response.statusText}`));
    }

    return { ...item, Id: itemId };
  }

  public async deleteItem(list: IListIdentifier, itemId: number): Promise<void> {
    const url = `${this.endpoint(itemId)}?${this.targetQuery(list)}`;
    const response = await this.send(url, { method: 'DELETE' });
    if (!response.ok) {
      throw new Error(await this.errorMessage(response, `Failed to delete item ${itemId}: ${response.statusText}`));
    }
  }
}
