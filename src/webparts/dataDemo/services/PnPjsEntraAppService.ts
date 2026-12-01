// ABOUTME: PnPjs + Entra App: list CRUD through the elevated Azure Functions API at /api/entra,
// ABOUTME: driven by PnPjs's low-level Queryable pipeline with the BearerToken behavior.

import {
  Queryable,
  get,
  post,
  patch,
  del,
  op,
  body,
  headers,
  BearerToken,
  DefaultParse,
  BrowserFetchWithRetry,
  ResolveOnData,
  RejectOnError
} from '@pnp/queryable';
import { IEventItem } from '../models/IEventItem';
import { ISpService, IListIdentifier } from '../models/ISpService';

// The same field set the SharePoint services request, so the table renders
// identically regardless of which endpoint produced the rows.
const READ_SELECT = [
  'Id', 'Title', 'Session', 'SessionDate', 'SessionType', 'EventSite', 'SessionLink',
  'Speaker/Id', 'Speaker/Title', 'Speaker/EMail'
].join(',');

// Read responses are shaped { mode, operation: 'read', item: <array> }; writes
// echo the affected row as { ..., item: <object> }.
interface IApiReadResponse { item?: IEventItem[]; }
interface IApiWriteResponse { item: IEventItem; }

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

export class PnPjsEntraAppService implements ISpService {
  // One configured Queryable. Per-request children are cloned from it and
  // inherit its behaviors (auth, parse, fetch), so each method only sets the
  // path + query string.
  private readonly api: Queryable;

  constructor(apiBaseUrl: string, private readonly siteUrl: string, accessToken: string) {
    this.api = new Queryable(apiBaseUrl.replace(/\/$/, ''))
      .using(BrowserFetchWithRetry())
      // DefaultParse throws an HttpRequestError on non-2xx and yields parsed JSON
      // on success — the methods below never touch response.ok or .json().
      .using(DefaultParse())
      // A bare Queryable doesn't settle its own promise: ResolveOnData resolves it
      // when data is emitted, RejectOnError rejects it on failure. The spfi/graphfi
      // SPFx bundles add these for us; here we wire them by hand. Without them
      // every call hangs forever.
      .using(ResolveOnData(), RejectOnError())
      // Attach the bearer token (acquired by the caller for the API's app
      // registration) to every request.
      .using(BearerToken(accessToken));
  }

  // Builds a child Queryable for /api/entra[/id], inheriting the base's behaviors.
  // The (parent, path) form combines the base URL with the path; the [parent, path]
  // tuple form would instead REPLACE the base URL, so we must not use it here.
  private endpoint(itemId?: number): Queryable {
    const path = itemId === undefined ? 'api/entra' : `api/entra/${itemId}`;
    return new Queryable(this.api, path);
  }

  // siteUrl/listTitle ride in the query string for GET/DELETE (no body); the
  // API's resolveTarget accepts them there or in the JSON body.
  private withTarget(q: Queryable, list: IListIdentifier): Queryable {
    q.query.set('siteUrl', this.siteUrl);
    q.query.set('listTitle', list.title);
    return q;
  }

  // READ: PnPjs runs the GET, error-checks, and parses — we just read .item.
  public async getItems(list: IListIdentifier): Promise<IEventItem[]> {
    const q = this.withTarget(this.endpoint(), list);
    q.query.set('$select', READ_SELECT);
    q.query.set('$expand', 'Speaker');
    q.query.set('$filter', `SessionDate ge datetime'${startOfTodayIso()}'`);
    q.query.set('$orderby', 'SessionDate asc');

    const result = await op<IApiReadResponse>(q, get);
    return result.item ?? [];
  }

  // CREATE: body() JSON-stringifies the payload; headers() sets content-type.
  public async createItem(list: IListIdentifier, item: IEventItem): Promise<IEventItem> {
    const result = await op<IApiWriteResponse>(
      this.endpoint(),
      post,
      body(
        { siteUrl: this.siteUrl, listTitle: list.title, fields: toWritePayload(item) },
        headers({ 'content-type': 'application/json' })
      )
    );
    return result.item;
  }

  public async updateItem(list: IListIdentifier, itemId: number, item: IEventItem): Promise<IEventItem> {
    await op(
      this.endpoint(itemId),
      patch,
      body(
        { siteUrl: this.siteUrl, listTitle: list.title, fields: toWritePayload(item) },
        headers({ 'content-type': 'application/json' })
      )
    );
    return { ...item, Id: itemId };
  }

  public async deleteItem(list: IListIdentifier, itemId: number): Promise<void> {
    await op(this.withTarget(this.endpoint(itemId), list), del);
  }
}
