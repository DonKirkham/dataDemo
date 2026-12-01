// ABOUTME: SPFx + MS Graph: list CRUD through the built-in MSGraphClientV3 against /sites/{id}/lists.
// ABOUTME: No extra packages — maps between Graph's fields payloads and the IEventItem model.

import { MSGraphClientV3 } from '@microsoft/sp-http';
import { IEventItem, ISpeaker, IUrlField, SessionType } from '../models/IEventItem';
import { ISpService, IListIdentifier } from '../models/ISpService';

const FIELD_SELECT = 'Title,Session,SessionDate,SessionType,EventSite,Speaker';

// Graph's shape for a list item: column values live under `fields`.
interface IGraphSpeakerLookup {
  LookupId: number;
  LookupValue?: string;
  Email?: string;
}

interface IGraphUrlField {
  Description?: string;
  Url?: string;
}

interface IGraphFields {
  Title?: string;
  Session?: string;
  SessionDate?: string;
  SessionType?: string;
  EventSite?: string | IGraphUrlField;
  Speaker?: IGraphSpeakerLookup[];
}

interface IGraphListItem {
  id: string;
  fields?: IGraphFields;
}

// Graph's $filter on dates rejects fractional seconds, so trim the millis.
function startOfTodayIsoNoMs(): string {
  const now = new Date();
  const midnight = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  return midnight.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

function fromGraphItem(graphItem: IGraphListItem): IEventItem {
  const f = graphItem.fields ?? {};
  const speakers: ISpeaker[] | undefined = f.Speaker?.map((s) => ({
    Id: s.LookupId,
    Title: s.LookupValue ?? '',
    EMail: s.Email
  }));
  const eventSite: IUrlField | undefined = typeof f.EventSite === 'string'
    ? { Url: f.EventSite }
    : f.EventSite?.Url
      ? { Url: f.EventSite.Url, Description: f.EventSite.Description }
      : undefined;

  return {
    Id: parseInt(graphItem.id, 10),
    Title: f.Title ?? '',
    Session: f.Session,
    SessionDate: f.SessionDate,
    SessionType: f.SessionType as SessionType | undefined,
    EventSite: eventSite,
    Speaker: speakers
  };
}

// Graph can't write the Speaker lookup through /fields, so it is left out here
// (the UI disables the Speaker picker on this endpoint).
function toGraphWriteFields(item: IEventItem): Record<string, unknown> {
  const fields: Record<string, unknown> = { Title: item.Title };
  if (item.Session !== undefined) fields.Session = item.Session;
  if (item.SessionDate !== undefined) fields.SessionDate = item.SessionDate;
  if (item.SessionType !== undefined) fields.SessionType = item.SessionType;
  if (item.EventSite !== undefined) {
    fields.EventSite = item.EventSite?.Url
      ? { Url: item.EventSite.Url, Description: item.EventSite.Description ?? item.EventSite.Url }
      : null;
  }
  return fields;
}

export class SpfxGraphService implements ISpService {
  constructor(
    private graphClient: MSGraphClientV3,
    private siteId: string
  ) {}

  public async getItems(list: IListIdentifier): Promise<IEventItem[]> {
    const qs = [
      `expand=fields(select=${FIELD_SELECT})`,
      `$filter=fields/SessionDate ge '${startOfTodayIsoNoMs()}'`,
      `$orderby=fields/SessionDate asc`
    ].join('&');
    const response = await this.graphClient
      .api(`/sites/${this.siteId}/lists/${list.id}/items`)
      .version('v1.0')
      .header('Prefer', 'HonorNonIndexedQueriesWarningMayFailRandomly')
      .query(qs)
      .get();

    return (response.value as IGraphListItem[]).map(fromGraphItem);
  }

  public async createItem(list: IListIdentifier, item: IEventItem): Promise<IEventItem> {
    const graphFields: Record<string, unknown> = toGraphWriteFields(item);
    const response = await this.graphClient
      .api(`/sites/${this.siteId}/lists/${list.id}/items`)
      .version('v1.0')
      .post({ fields: graphFields });

    return fromGraphItem(response as IGraphListItem);
  }

  public async updateItem(list: IListIdentifier, itemId: number, item: IEventItem): Promise<IEventItem> {
    const graphFields: Record<string, unknown> = toGraphWriteFields(item);
    await this.graphClient
      .api(`/sites/${this.siteId}/lists/${list.id}/items/${itemId}/fields`)
      .version('v1.0')
      .patch(graphFields);

    return { ...item, Id: itemId };
  }

  public async deleteItem(list: IListIdentifier, itemId: number): Promise<void> {
    await this.graphClient
      .api(`/sites/${this.siteId}/lists/${list.id}/items/${itemId}`)
      .version('v1.0')
      .delete();
  }
}
