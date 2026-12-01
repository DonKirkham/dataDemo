// ABOUTME: PnPjs + MS Graph: list CRUD through @pnp/graph's fluent API (PnP JS v4).
// ABOUTME: Sets up its own graphfi (optionally with session caching) and adds the $batch lifecycle demo.

import { WebPartContext } from '@microsoft/sp-webpart-base';
import { graphfi, GraphFI, SPFx } from '@pnp/graph';
import '@pnp/graph/sites';
import '@pnp/graph/lists';
import '@pnp/graph/list-item';
import type { IListItems } from '@pnp/graph/list-item';
import { GraphQueryable, IGraphQueryable, graphPatch } from '@pnp/graph/graphqueryable';
import '@pnp/graph/batching';
import { Caching, InjectHeaders, body } from '@pnp/queryable';
import { IEventItem, ISpeaker, IUrlField, SessionType } from '../models/IEventItem';
import { ISpService, IListIdentifier } from '../models/ISpService';
import { IBatchDemoService, IBatchDemoPhase, IBatchDemoResult } from '../models/IBatchDemoService';

const FIELD_SELECT = 'Title,Session,SessionDate,SessionType,EventSite,Speaker';
const PREFER_NONINDEXED = 'HonorNonIndexedQueriesWarningMayFailRandomly';

// Graph caps a single JSON $batch at 20 sub-requests; PnPjs chunks beyond that.
const GRAPH_BATCH_LIMIT = 20;

// Marker title for the items the batch demo creates, so a later run can find and
// clean them up regardless of how the previous run ended.
const SAMPLE_PREFIX = 'SAMPLE:';
const SAMPLE_TITLE = 'SAMPLE: New event. ID: ';
const DEMO_COUNT = 10;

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

interface IGraphAddResult {
  id: string;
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

export class PnPjsGraphService implements ISpService, IBatchDemoService {
  private readonly graph: GraphFI;

  constructor(context: WebPartContext, private siteId: string, useCache: boolean) {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    this.graph = graphfi().using(SPFx(context as any));
    if (useCache) {
      this.graph.using(Caching({ store: 'session' }));
    }
  }

  // The list's items collection, optionally from a batched root.
  private items(list: IListIdentifier, root: GraphFI = this.graph): IListItems {
    return root.sites.getById(this.siteId).lists.getById(list.id).items;
  }

  // The /fields endpoint of one item — Graph writes column values here, not on
  // the item itself. Optionally from a batched root so it joins the batch.
  private fields(list: IListIdentifier, id: string, root: GraphFI = this.graph): IGraphQueryable {
    return GraphQueryable(this.items(list, root).getById(id), 'fields');
  }

  // READ: upcoming sessions with the Speaker lookup expanded, sorted by date.
  public async getItems(list: IListIdentifier): Promise<IEventItem[]> {
    const itemsQuery = this.items(list).using(InjectHeaders({ Prefer: PREFER_NONINDEXED }));

    itemsQuery.query.set('expand', `fields(select=${FIELD_SELECT})`);
    itemsQuery.query.set('$filter', `fields/SessionDate ge '${startOfTodayIsoNoMs()}'`);
    itemsQuery.query.set('$orderby', 'fields/SessionDate asc');

    const items = await itemsQuery() as IGraphListItem[];
    return items.map(fromGraphItem);
  }

  // CREATE: add a new event item.
  public async createItem(list: IListIdentifier, item: IEventItem): Promise<IEventItem> {
    const result = await this.items(list).add({ fields: toGraphWriteFields(item) }) as IGraphAddResult;
    return { ...item, Id: parseInt(result.id, 10) };
  }

  // UPDATE: PATCH the item's /fields endpoint with the column values.
  public async updateItem(list: IListIdentifier, itemId: number, item: IEventItem): Promise<IEventItem> {
    await graphPatch(this.fields(list, itemId.toString()), body(toGraphWriteFields(item)));
    return { ...item, Id: itemId };
  }

  // DELETE: remove an item by id.
  public async deleteItem(list: IListIdentifier, itemId: number): Promise<void> {
    await this.items(list).getById(itemId.toString()).delete();
  }

  // PnPjs-only: a create/update/delete lifecycle, each phase sent as one $batch.
  // Graph caps a $batch at 20 sub-requests, so the request count is split there too.
  public async runBatchDemo(
    list: IListIdentifier,
    batchSize: number,
    onPhase?: (phase: IBatchDemoPhase) => Promise<void> | void
  ): Promise<IBatchDemoResult> {
    const phases: IBatchDemoPhase[] = [];
    const effectiveSize = Math.min(batchSize, GRAPH_BATCH_LIMIT);
    const requestsFor = (ops: number): number => (ops === 0 ? 0 : Math.ceil(ops / effectiveSize));
    const report = async (name: string, label: string, operations: number): Promise<void> => {
      const phase = { name, label, operations, requests: requestsFor(operations) };
      phases.push(phase);
      if (onPhase) await onPhase(phase);
    };

    // PHASE 1 — cleanup: find leftover SAMPLE items (filtered client-side, since
    // Graph column filters are limited), then delete them in one batch.
    const scan = this.items(list).using(InjectHeaders({ Prefer: PREFER_NONINDEXED }));
    scan.query.set('expand', 'fields(select=Title)');
    scan.query.set('$top', '500');
    const rows = await scan() as { id: string; fields?: { Title?: string } }[];
    const staleIds = rows.filter((r) => (r.fields?.Title ?? '').indexOf(SAMPLE_PREFIX) === 0).map((r) => r.id);
    if (staleIds.length) {
      const [batch, execute] = this.graph.batched({ maxRequests: batchSize });
      const ops = staleIds.map((id) => this.items(list, batch).getById(id).delete());
      await execute();
      await Promise.all(ops);
    }
    await report('cleanup', `Deleted ${staleIds.length} leftover ${SAMPLE_PREFIX} item(s)`, staleIds.length);

    // PHASE 2 — create DEMO_COUNT items in one batch (dated today so they show).
    const nowIso = new Date().toISOString();
    const createFields: Record<string, unknown> = { Title: SAMPLE_TITLE, SessionDate: nowIso };
    const [createBatch, execCreate] = this.graph.batched({ maxRequests: batchSize });
    const createOps = Array.from({ length: DEMO_COUNT }, () =>
      this.items(list, createBatch).add({ fields: createFields })
    );
    await execCreate();
    const created = await Promise.all(createOps) as IGraphAddResult[];
    const ids = created.map((r) => r.id);
    await report('create', `Created ${ids.length} items`, ids.length);

    // PHASE 3 — update each item, appending its own id to the title.
    const [updateBatch, execUpdate] = this.graph.batched({ maxRequests: batchSize });
    const updateOps = ids.map((id) =>
      graphPatch(this.fields(list, id, updateBatch), body({ Title: `${SAMPLE_TITLE}${id}` }))
    );
    await execUpdate();
    await Promise.all(updateOps);
    await report('update', `Appended the id to ${ids.length} titles`, ids.length);

    // PHASE 4 — delete the odd-id items in one batch (even ids survive).
    const oddIds = ids.filter((id) => parseInt(id, 10) % 2 === 1);
    if (oddIds.length) {
      const [deleteBatch, execDelete] = this.graph.batched({ maxRequests: batchSize });
      const deleteOps = oddIds.map((id) => this.items(list, deleteBatch).getById(id).delete());
      await execDelete();
      await Promise.all(deleteOps);
    }
    await report('delete-odd', `Deleted ${oddIds.length} odd-id items`, oddIds.length);

    return {
      phases,
      totalOperations: phases.reduce((sum, p) => sum + p.operations, 0),
      totalRequests: phases.reduce((sum, p) => sum + p.requests, 0),
      batchSize
    };
  }
}
