// ABOUTME: SPFx + SharePoint: list CRUD through the built-in SPHttpClient against /_api/web/lists.
// ABOUTME: No extra packages — hand-built URLs, headers, and response parsing.

import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions } from '@microsoft/sp-http';
import { IEventItem } from '../models/IEventItem';
import { ISpService, IListIdentifier } from '../models/ISpService';

// Columns each read selects.
const SELECT_FIELDS: string[] = [
  'Id', 'Title', 'Session', 'SessionDate', 'SessionType', 'EventSite', 'SessionLink',
  'Speaker/Id', 'Speaker/Title', 'Speaker/EMail'
];

// SharePoint compares dates in UTC; anchor "today" at local midnight, then convert.
function startOfTodayIso(): string {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate()).toISOString();
}

// Shape an IEventItem into the REST write payload (lookup goes out as SpeakerId[]).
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

export class SpfxSharePointService implements ISpService {
  constructor(
    private spHttpClient: SPHttpClient,
    private siteUrl: string
  ) {}

  // READ: hand-build the URL, GET, check response.ok, then parse + unwrap .value.
  public async getItems(list: IListIdentifier): Promise<IEventItem[]> {
    const filter = `SessionDate ge datetime'${startOfTodayIso()}'`;
    const url = `${this.siteUrl}/_api/web/lists/getbytitle('${list.title}')/items`
      + `?$select=${SELECT_FIELDS.join(',')}`
      //+ `&$top=5` // Uncomment this line to show how paging works
      + `&$expand=Speaker`
      + `&$filter=${encodeURIComponent(filter)}`
      + `&$orderby=SessionDate asc`;
    const response = await this.spHttpClient.get(url, SPHttpClient.configurations.v1);

    if (!response.ok) {
      throw new Error(`Failed to get items: ${response.statusText}`);
    }

    const data = await response.json();
    return data.value as IEventItem[];
  }

  // CREATE: hand-build the URL, JSON.stringify the body, POST, check, parse.
  public async createItem(list: IListIdentifier, item: IEventItem): Promise<IEventItem> {
    const url = `${this.siteUrl}/_api/web/lists/getbytitle('${list.title}')/items`;
    const options: ISPHttpClientOptions = {
      body: JSON.stringify(toWritePayload(item))
    };

    const response: SPHttpClientResponse = await this.spHttpClient.post(
      url,
      SPHttpClient.configurations.v1,
      options
    );

    if (!response.ok) {
      throw new Error(`Failed to create item: ${response.statusText}`);
    }

    return await response.json() as IEventItem;
  }

  // UPDATE: POST with IF-MATCH + X-HTTP-Method: MERGE headers set by hand.
  public async updateItem(list: IListIdentifier, itemId: number, item: IEventItem): Promise<IEventItem> {
    const url = `${this.siteUrl}/_api/web/lists/getbytitle('${list.title}')/items(${itemId})`;
    const options: ISPHttpClientOptions = {
      headers: {
        'IF-MATCH': '*',
        'X-HTTP-Method': 'MERGE'
      },
      body: JSON.stringify(toWritePayload(item))
    };

    const response = await this.spHttpClient.post(url, SPHttpClient.configurations.v1, options);

    if (!response.ok) {
      throw new Error(`Failed to update item ${itemId}: ${response.statusText}`);
    }

    return { ...item, Id: itemId };
  }

  // DELETE: POST with IF-MATCH + X-HTTP-Method: DELETE headers set by hand.
  public async deleteItem(list: IListIdentifier, itemId: number): Promise<void> {
    const url = `${this.siteUrl}/_api/web/lists/getbytitle('${list.title}')/items(${itemId})`;
    const options: ISPHttpClientOptions = {
      headers: {
        'IF-MATCH': '*',
        'X-HTTP-Method': 'DELETE'
      }
    };

    const response = await this.spHttpClient.post(url, SPHttpClient.configurations.v1, options);

    if (!response.ok) {
      throw new Error(`Failed to delete item ${itemId}: ${response.statusText}`);
    }
  }
}
