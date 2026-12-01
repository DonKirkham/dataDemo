// ABOUTME: The Events panel: a CRUD table over the selected SharePoint list for one transport/endpoint pair.
// ABOUTME: Builds its ISpService via the factory, checks the user's list permissions, and owns the dialog and batch demo.

import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import styles from './EventsPanel.module.scss';
import { IEventItem, ISpeaker, SessionType } from '../../models/IEventItem';
import { ISpService, IListIdentifier } from '../../models/ISpService';
import { IBatchDemoService, IBatchDemoResult } from '../../models/IBatchDemoService';
import { Transport, Endpoint, ISiteInfo } from '../../models/IDemoSelection';
import { SpServiceFactory } from '../../services/SpServiceFactory';
import { ListPermissionsService, IListPermissions } from '../../services/ListPermissionsService';
import { Logger } from '../../utilities/logger';
import {
  DetailsList,
  DetailsListLayoutMode,
  SelectionMode,
  IColumn,
  PrimaryButton,
  DefaultButton,
  TextField,
  MessageBar,
  MessageBarType,
  Spinner,
  SpinnerSize,
  Stack,
  IStackTokens,
  IconButton,
  Dialog,
  DialogType,
  DialogFooter,
  DatePicker,
  Dropdown,
  IDropdownOption,
  Checkbox
} from '@fluentui/react';
import { PeoplePicker, PrincipalType } from '@pnp/spfx-controls-react/lib/PeoplePicker';

const SESSION_TYPE_OPTIONS: IDropdownOption[] = [
  { key: '30 minute session', text: '30 minute session' },
  { key: '45 minute session', text: '45 minute session' },
  { key: '50 minute session', text: '50 minute session' },
  { key: '60 minute session', text: '60 minute session' },
  { key: '70 minute session', text: '70 minute session' },
  { key: '75 minute session', text: '75 minute session' },
  { key: 'Half day workshop', text: 'Half day workshop' },
  { key: 'Full day workshop', text: 'Full day workshop' }
];

const stackTokens: IStackTokens = { childrenGap: 10 };

// Fixed batch size for the lifecycle demo (10-item phases fit in one $batch;
// Graph caps a $batch at 20 anyway).
const BATCH_DEMO_SIZE = 20;

// The elevated-API endpoints write app-only via the Azure Function, so their
// Add/Edit/Delete actions stay enabled regardless of the user's own list
// permissions. Every other (user-identity) endpoint is gated on those perms.
const ELEVATED_ENDPOINTS: Endpoint[] = ['Azure Function', 'Entra App'];

const FULL_PERMISSIONS: IListPermissions = { canRead: true, canAdd: true, canEdit: true, canDelete: true };
const NO_PERMISSIONS: IListPermissions = { canRead: false, canAdd: false, canEdit: false, canDelete: false };

interface IEventsPanelProps {
  context: WebPartContext;
  factory: SpServiceFactory;
  transport: Transport;
  endpoint: Endpoint;
  site: ISiteInfo;
  list: IListIdentifier;
}

const EventsPanel = (props: IEventsPanelProps): React.ReactElement => {
  const { context, factory, transport, endpoint, site, list } = props;

  const [service, setService] = React.useState<ISpService | undefined>(undefined);
  const [items, setItems] = React.useState<IEventItem[]>([]);
  const [loading, setLoading] = React.useState(false);
  const [error, setError] = React.useState<string | undefined>(undefined);
  const [showDialog, setShowDialog] = React.useState(false);
  const [editItem, setEditItem] = React.useState<IEventItem>({ Title: '' });
  const [isEditing, setIsEditing] = React.useState(false);
  // The signed-in user's own permissions on the list (NO_PERMISSIONS until resolved).
  const [permissions, setPermissions] = React.useState<IListPermissions>(NO_PERMISSIONS);
  const [permissionsLoaded, setPermissionsLoaded] = React.useState(false);
  // PnPjs-only option: toggles the Caching behavior on the spfi/graphfi instance.
  const [useCache, setUseCache] = React.useState(false);
  // The batch lifecycle demo: running flag + the last run's request summary.
  const [batchDemoRunning, setBatchDemoRunning] = React.useState(false);
  const [batchDemoResult, setBatchDemoResult] = React.useState<IBatchDemoResult | undefined>(undefined);

  // Caching/batching are PnPjs features and only meaningful on the two tabs that
  // read SharePoint data via PnPjs (SharePoint REST + Graph).
  const supportsPnpOptions =
    transport === 'PnPjs' && (endpoint === 'SharePoint' || endpoint === 'MS Graph (SP)');

  // On the elevated-API tabs the Azure Function writes app-only, so the user's
  // own permissions don't apply — Add/Edit/Delete stay enabled. Everywhere else
  // the buttons follow the user's effective list permissions.
  const isElevated = ELEVATED_ENDPOINTS.indexOf(endpoint) >= 0;
  const effectivePermissions = isElevated ? FULL_PERMISSIONS : permissions;

  // `silent` skips the loading spinner — used for live refreshes between batch
  // demo phases so the table updates in place without flickering to a spinner.
  const loadItems = React.useCallback(async (svc: ISpService, silent = false): Promise<void> => {
    Logger.info(`loadItems: requesting items from list ${list.title}`);
    if (!silent) setLoading(true);
    setError(undefined);

    try {
      const result = await svc.getItems(list);
      Logger.debug(`loadItems: received ${result.length} item(s)`, result);
      setItems(result);
      if (!silent) setLoading(false);
    } catch (err) {
      Logger.error(`loadItems failed: ${(err as Error).message}`, err);
      if (!silent) setLoading(false);
      setError(`Failed to load items: ${(err as Error).message}`);
    }
  }, [list]);

  // Resolve the user's effective list permissions whenever the target list
  // changes. Endpoint-independent: it reflects what the user can do directly.
  React.useEffect(() => {
    let cancelled = false;
    setPermissionsLoaded(false);
    new ListPermissionsService(context).getListPermissions(site, list)
      .then((perms) => {
        if (cancelled) return;
        Logger.debug(`permissions: read=${perms.canRead}, add=${perms.canAdd}, edit=${perms.canEdit}, delete=${perms.canDelete}`);
        setPermissions(perms);
        setPermissionsLoaded(true);
      })
      .catch((err) => {
        if (cancelled) return;
        Logger.error(`failed to read list permissions: ${(err as Error).message}`, err);
        setPermissions(NO_PERMISSIONS);
        setPermissionsLoaded(true);
      });
    return () => { cancelled = true; };
  }, [context, site.id, list.id]);

  // Build the service for the active transport/endpoint and load the list.
  // Re-runs (and resets the panel) whenever any of those inputs change.
  React.useEffect(() => {
    let cancelled = false;
    Logger.debug(`EventsPanel init: transport=${transport}, endpoint=${endpoint}, cache=${useCache}`);
    setService(undefined);
    setItems([]);
    setError(undefined);
    setBatchDemoResult(undefined);
    setLoading(true);

    factory.createSpService(transport, endpoint, site, useCache)
      .then(async (svc) => {
        if (cancelled) return;
        setService(svc);
        await loadItems(svc);
      })
      .catch((err) => {
        if (cancelled) return;
        Logger.error(`EventsPanel init failed: ${(err as Error).message}`, err);
        setLoading(false);
        setError(`Failed to initialize service: ${(err as Error).message}`);
      });
    return () => { cancelled = true; };
  }, [factory, transport, endpoint, site.id, list.id, useCache, loadItems]);

  const onAddItem = React.useCallback((): void => {
    setShowDialog(true);
    setEditItem({ Title: '' });
    setIsEditing(false);
  }, []);

  const onEditItem = React.useCallback((item: IEventItem): void => {
    setShowDialog(true);
    setEditItem({ ...item });
    setIsEditing(true);
  }, []);

  const onCloseDialog = React.useCallback((): void => {
    setShowDialog(false);
  }, []);

  const onSaveItem = React.useCallback(async (): Promise<void> => {
    if (!service) return;

    Logger.info(`onSaveItem: ${isEditing ? 'update' : 'create'} item${isEditing ? ` id=${editItem.Id}` : ''}`);
    setShowDialog(false);
    setLoading(true);

    try {
      if (isEditing && editItem.Id) {
        const updated = await service.updateItem(list, editItem.Id, editItem);
        Logger.debug('onSaveItem update result:', updated);
      } else {
        const created = await service.createItem(list, editItem);
        Logger.debug('onSaveItem create result:', created);
      }
      await loadItems(service);
    } catch (err) {
      Logger.error(`onSaveItem failed: ${(err as Error).message}`, err);
      setLoading(false);
      setError(`Failed to save item: ${(err as Error).message}`);
    }
  }, [service, list, isEditing, editItem, loadItems]);

  const onDeleteItem = React.useCallback(async (id: number): Promise<void> => {
    if (!service) return;

    Logger.info(`onDeleteItem: deleting id=${id}`);
    setLoading(true);

    try {
      await service.deleteItem(list, id);
      Logger.debug(`onDeleteItem: deleted id=${id}`);
      await loadItems(service);
    } catch (err) {
      Logger.error(`onDeleteItem failed: ${(err as Error).message}`, err);
      setLoading(false);
      setError(`Failed to delete item: ${(err as Error).message}`);
    }
  }, [service, list, loadItems]);

  // Runs the PnPjs batch lifecycle demo (cleanup → create → update → delete-odd),
  // refreshing the table after each phase so the audience sees it happen live.
  const onRunBatchDemo = React.useCallback(async (): Promise<void> => {
    const demo = service as Partial<IBatchDemoService> | undefined;
    if (!service || !demo?.runBatchDemo) return;

    Logger.info(`onRunBatchDemo: starting (batchSize=${BATCH_DEMO_SIZE})`);
    setBatchDemoRunning(true);
    setBatchDemoResult(undefined);
    setError(undefined);

    try {
      const result = await demo.runBatchDemo(list, BATCH_DEMO_SIZE, async (phase) => {
        Logger.info(`batch demo: ${phase.label} — ${phase.operations} op(s) in ${phase.requests} $batch request(s)`);
        await loadItems(service, true);
      });
      Logger.debug('onRunBatchDemo result:', result);
      setBatchDemoResult(result);
    } catch (err) {
      Logger.error(`onRunBatchDemo failed: ${(err as Error).message}`, err);
      setError(`Batch demo failed: ${(err as Error).message}`);
    } finally {
      setBatchDemoRunning(false);
    }
  }, [service, list, loadItems]);

  // No read access (user-identity tabs) → friendly message instead of the panel.
  if (!isElevated && permissionsLoaded && !effectivePermissions.canRead) {
    return (
      <MessageBar messageBarType={MessageBarType.warning} data-automation-id="dataDemo-message-noaccess">
        You don&rsquo;t have access to view <strong>{list.title}</strong>. Ask the site owner to grant
        you at least Read permission on this list, then refresh the page.
      </MessageBar>
    );
  }

  // Everything that must be ready before the panel is revealed: the service,
  // the permission check (user-identity tabs), and the item load. A single
  // "Loading..." message covers all of it so the buttons and table appear
  // together, never staggered — unless an error needs to be shown.
  const initializing = !service || (!isElevated && !permissionsLoaded);
  if (!error && (initializing || loading)) {
    return (
      <Spinner size={SpinnerSize.large} label="Loading..." className={styles.loadingSpinner} data-automation-id="dataDemo-spinner-loading" />
    );
  }

  // An error before the panel can render (e.g. the service failed to init).
  if (!service) {
    return (
      <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError(undefined)} data-automation-id="dataDemo-message-error">
        {error}
      </MessageBar>
    );
  }

  const columns: IColumn[] = [
    {
      key: 'actions',
      name: 'Actions',
      minWidth: 60,
      maxWidth: 70,
      onRender: (item: IEventItem) => (
        <Stack horizontal tokens={{ childrenGap: 4 }}>
          <IconButton
            iconProps={{ iconName: 'Edit' }}
            title={effectivePermissions.canEdit ? 'Edit' : 'You have read-only access to this list.'}
            ariaLabel="Edit item"
            disabled={!effectivePermissions.canEdit}
            data-automation-id={`dataDemo-button-edit-${item.Id}`}
            onClick={() => onEditItem(item)}
          />
          <IconButton
            iconProps={{ iconName: 'Delete' }}
            title={effectivePermissions.canDelete ? 'Delete' : 'You have read-only access to this list.'}
            ariaLabel="Delete item"
            disabled={!effectivePermissions.canDelete}
            data-automation-id={`dataDemo-button-delete-${item.Id}`}
            onClick={() => onDeleteItem(item.Id!)}
          />
        </Stack>
      )
    },
    {
      key: 'SessionDate',
      name: 'Date',
      fieldName: 'SessionDate',
      minWidth: 70,
      maxWidth: 80,
      isResizable: true,
      onRender: (item: IEventItem) =>
        item.SessionDate ? new Date(item.SessionDate).toLocaleDateString() : ''
    },
    { key: 'Title', name: 'Event', fieldName: 'Title', minWidth: 150, maxWidth: 200, isResizable: true, isMultiline: true },
    { key: 'Session', name: 'Session', fieldName: 'Session', minWidth: 320, maxWidth: 600, isResizable: true, isMultiline: true },
    { key: 'SessionType', name: 'Type', fieldName: 'SessionType', minWidth: 90, maxWidth: 130, isResizable: true, isMultiline: true },
    {
      key: 'Speaker',
      name: 'Speaker',
      minWidth: 100,
      maxWidth: 160,
      isResizable: true,
      isMultiline: true,
      onRender: (item: IEventItem) =>
        item.Speaker?.map((s) => s.Title).join(', ') ?? ''
    },
    {
      key: 'EventSite',
      name: 'Event Site',
      minWidth: 140,
      maxWidth: 240,
      isResizable: true,
      onRender: (item: IEventItem) =>
        item.EventSite?.Url ? (
          <a href={item.EventSite.Url} target="_blank" rel="noreferrer">
            {item.EventSite.Description || item.EventSite.Url}
          </a>
        ) : null
    }
  ];

  return (
    <div className={styles.eventsPanel}>
      {error && (
        <MessageBar
          messageBarType={MessageBarType.error}
          onDismiss={() => setError(undefined)}
          data-automation-id="dataDemo-message-error"
        >
          {error}
        </MessageBar>
      )}

      <div className={styles.toolbar}>
        <Stack horizontal verticalAlign="center" tokens={stackTokens} horizontalAlign="center">
          <PrimaryButton
            text="Add Item"
            iconProps={{ iconName: 'Add' }}
            onClick={onAddItem}
            disabled={!effectivePermissions.canAdd}
            title={effectivePermissions.canAdd ? undefined : 'You have read-only access to this list.'}
            className={styles.addButton}
            data-automation-id="dataDemo-button-add"
          />
          <DefaultButton
            text="Refresh"
            iconProps={{ iconName: 'Refresh' }}
            onClick={() => { setBatchDemoResult(undefined); loadItems(service).catch(() => { /* handled */ }); }}
            className={styles.refreshButton}
            data-automation-id="dataDemo-button-refresh"
          />
        </Stack>

        {supportsPnpOptions && (
          <Stack horizontal verticalAlign="center" tokens={stackTokens} className={styles.toolbarRight}>
            <Checkbox
              label="Use Cache"
              checked={useCache}
              onChange={(_e, checked) => setUseCache(!!checked)}
              className={styles.useCacheCheckbox}
              data-automation-id="dataDemo-checkbox-cache"
            />
            <PrimaryButton
              text={batchDemoRunning ? 'Running…' : 'Batch Demo'}
              iconProps={{ iconName: 'Lightningbolt' }}
              onClick={onRunBatchDemo}
              disabled={
                batchDemoRunning ||
                !effectivePermissions.canAdd || !effectivePermissions.canEdit || !effectivePermissions.canDelete
              }
              title={
                effectivePermissions.canAdd && effectivePermissions.canEdit && effectivePermissions.canDelete
                  ? 'Create, update, and delete SAMPLE items — each phase sent as one $batch.'
                  : 'Needs add/edit/delete permission on this list.'
              }
              className={styles.batchDemoButton}
              data-automation-id="dataDemo-button-batchdemo"
            />
          </Stack>
        )}
      </div>

      {supportsPnpOptions && batchDemoResult && (
        <div className={styles.batchDemoResult} data-automation-id="dataDemo-batchdemo-result">
          {batchDemoResult.totalOperations} operations in{' '}
          <strong>{batchDemoResult.totalRequests} $batch request(s)</strong>{' '}
          (batch size {batchDemoResult.batchSize}) —{' '}
          {batchDemoResult.phases.map((p) => `${p.name} ${p.operations}`).join(', ')}
        </div>
      )}

      <DetailsList
        items={items}
        columns={columns}
        layoutMode={DetailsListLayoutMode.justified}
        selectionMode={SelectionMode.none}
        data-automation-id="dataDemo-list-items"
      />

      <Dialog
        hidden={!showDialog}
        onDismiss={onCloseDialog}
        dialogContentProps={{
          type: DialogType.normal,
          title: isEditing ? 'Edit Event' : 'Add Event'
        }}
        modalProps={{ isBlocking: true }}
        minWidth={520}
      >
        <Stack tokens={stackTokens} key={isEditing ? `edit-${editItem.Id ?? 'new'}` : 'add'}>
          <TextField
            label="Event"
            value={editItem.Title}
            onChange={(_e, val) => setEditItem({ ...editItem, Title: val || '' })}
            required
            data-automation-id="dataDemo-input-title"
          />
          <TextField
            label="Session"
            value={editItem.Session ?? ''}
            onChange={(_e, val) => setEditItem({ ...editItem, Session: val || '' })}
            data-automation-id="dataDemo-input-session"
          />
          <DatePicker
            label="Date"
            textField={{
              onRenderLabel: () => (
                <label className={styles.required}>
                  Date<span aria-hidden="true"> *</span>
                </label>
              )
            }}
            value={editItem.SessionDate ? new Date(editItem.SessionDate) : undefined}
            onSelectDate={(d) =>
              setEditItem({ ...editItem, SessionDate: d ? d.toISOString() : undefined })
            }
            data-automation-id="dataDemo-input-sessionDate"
          />
          <Dropdown
            label="Session Type"
            selectedKey={editItem.SessionType}
            options={SESSION_TYPE_OPTIONS}
            onChange={(_e, opt) =>
              setEditItem({ ...editItem, SessionType: opt?.key as SessionType })
            }
            data-automation-id="dataDemo-input-sessionType"
          />
          <PeoplePicker
            context={{
              absoluteUrl: context.pageContext.web.absoluteUrl,
              // eslint-disable-next-line @typescript-eslint/no-explicit-any
              msGraphClientFactory: context.msGraphClientFactory as any,
              // eslint-disable-next-line @typescript-eslint/no-explicit-any
              spHttpClient: context.spHttpClient as any
            }}
            webAbsoluteUrl={site.url}
            titleText={endpoint === 'MS Graph (SP)' ? 'Speaker (read-only on Graph)' : 'Speaker'}
            personSelectionLimit={10}
            principalTypes={[PrincipalType.User]}
            resolveDelay={300}
            disabled={endpoint === 'MS Graph (SP)'}
            defaultSelectedUsers={editItem.Speaker?.map((s) => s.EMail ?? s.Title) ?? []}
            onChange={(people) => {
              const speakers: ISpeaker[] = people.map((p) => ({
                Id: parseInt(p.id ?? '0', 10),
                Title: p.text ?? '',
                EMail: p.secondaryText
              }));
              setEditItem({ ...editItem, Speaker: speakers });
            }}
            ensureUser
            data-automation-id="dataDemo-input-speaker"
          />
          <TextField
            label="Event Site URL"
            value={editItem.EventSite?.Url ?? ''}
            onChange={(_e, val) =>
              setEditItem({
                ...editItem,
                EventSite: { Url: val || '', Description: val || '' }
              })
            }
            data-automation-id="dataDemo-input-eventSiteUrl"
          />
        </Stack>
        <DialogFooter>
          <PrimaryButton
            text="Save"
            onClick={onSaveItem}
            disabled={
              !editItem.Title || !editItem.SessionDate ||
              (isEditing ? !effectivePermissions.canEdit : !effectivePermissions.canAdd)
            }
            data-automation-id="dataDemo-button-save"
          />
          <DefaultButton
            text="Cancel"
            onClick={onCloseDialog}
            data-automation-id="dataDemo-button-cancel"
          />
        </DialogFooter>
      </Dialog>
    </div>
  );
};

export default EventsPanel;
