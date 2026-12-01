// ABOUTME: Host component for the DataDemo web part: two-tier Pivot tabs pick a transport
// ABOUTME: (SPFx/PnPjs) and an endpoint, then route to the panel that demonstrates that pair.

import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import styles from './DataDemo.module.scss';
import { IListIdentifier } from '../models/ISpService';
import { Transport, Endpoint, ISiteInfo } from '../models/IDemoSelection';
import { SpServiceFactory } from '../services/SpServiceFactory';
import JokePanel from './JokePanel/JokePanel';
import EventsPanel from './EventsPanel/EventsPanel';
import GraphExplorer from './GraphExplorer/GraphExplorer';
import { Logger } from '../utilities/logger';
import { Stack, IStackTokens, Pivot, PivotItem } from '@fluentui/react';

const stackTokens: IStackTokens = { childrenGap: 10 };

// Endpoints that render the "not implemented" placeholder. Empty now that every
// tab is backed by a real service; kept as an explicit list for future additions.
const PLACEHOLDER_ENDPOINTS: Endpoint[] = [];

const QUERY_PARAM_TRANSPORT = 'transport';
const QUERY_PARAM_ENDPOINT = 'endpoint';

const TRANSPORT_SLUG: Record<Transport, string> = {
  'SPFx': 'spfx',
  'PnPjs': 'pnpjs'
};
const ENDPOINT_SLUG: Record<Endpoint, string> = {
  'SharePoint': 'sharepoint',
  'MS Graph (SP)': 'graphsp',
  'Anonymous': 'anonymous',
  'MS Graph (Explorer)': 'graphexplorer',
  'Azure Function': 'azurefunction',
  'Entra App': 'entraapp'
};

const slugTo = <T extends string>(map: Record<T, string>, slug: string | undefined): T | undefined =>
  slug ? (Object.keys(map) as T[]).find((k) => map[k] === slug) : undefined;

const readDemoQueryParams = (): { transport?: Transport; endpoint?: Endpoint } => {
  const params = new URLSearchParams(window.location.search);
  return {
    transport: slugTo(TRANSPORT_SLUG, params.get(QUERY_PARAM_TRANSPORT) ?? undefined),
    endpoint: slugTo(ENDPOINT_SLUG, params.get(QUERY_PARAM_ENDPOINT) ?? undefined)
  };
};

export interface IDataDemoProps {
  context: WebPartContext;
  factory: SpServiceFactory | undefined;
  site: ISiteInfo;
  list: IListIdentifier;
}

const DataDemo: React.FC<IDataDemoProps> = ({ context, factory, site, list }) => {
  const [transport, setTransport] = React.useState<Transport>(() => readDemoQueryParams().transport ?? 'SPFx');
  const [endpoint, setEndpoint] = React.useState<Endpoint>(() => {
    const q = readDemoQueryParams();
    const t = q.transport ?? 'SPFx';
    // No query params → default to the SPFx Anonymous demo.
    const e = q.endpoint ?? 'Anonymous';
    // The free-form Graph endpoint is SPFx-only; fall back if the URL combo is invalid.
    return e === 'MS Graph (Explorer)' && t !== 'SPFx' ? 'SharePoint' : e;
  });

  const onTransportChanged = React.useCallback((item?: PivotItem): void => {
    if (!item) return;
    const newTransport = item.props.itemKey as Transport;
    setTransport((prev) => {
      if (prev !== newTransport) Logger.info(`transport changed: ${prev} -> ${newTransport}`);
      return newTransport;
    });
    // The free-form Graph endpoint is SPFx-only; fall back to SharePoint if hidden.
    if (newTransport === 'PnPjs') {
      setEndpoint((prev) => (prev === 'MS Graph (Explorer)' ? 'SharePoint' : prev));
    }
  }, []);

  const onEndpointChanged = React.useCallback((item?: PivotItem): void => {
    if (!item) return;
    const newEndpoint = item.props.itemKey as Endpoint;
    setEndpoint((prev) => {
      if (prev !== newEndpoint) Logger.info(`endpoint changed: ${prev} -> ${newEndpoint}`);
      return newEndpoint;
    });
  }, []);

  // Reflect the active transport/endpoint in the URL so a browser refresh restores them.
  React.useEffect(() => {
    const tSlug = TRANSPORT_SLUG[transport];
    const eSlug = ENDPOINT_SLUG[endpoint];
    const params = new URLSearchParams(window.location.search);
    if (params.get(QUERY_PARAM_TRANSPORT) === tSlug && params.get(QUERY_PARAM_ENDPOINT) === eSlug) {
      return;
    }
    params.set(QUERY_PARAM_TRANSPORT, tSlug);
    params.set(QUERY_PARAM_ENDPOINT, eSlug);
    const newUrl = `${window.location.pathname}?${params.toString()}${window.location.hash}`;
    window.history.replaceState(undefined, '', newUrl);
  }, [transport, endpoint]);

  const renderPlaceholder = (): React.ReactElement => (
    <div className={styles.placeholder} data-automation-id={`dataDemo-placeholder-${endpoint}`}>
      <Stack tokens={stackTokens} horizontalAlign="center">
        <h3>{endpoint}</h3>
        <p>This demo is not yet implemented. Check back soon.</p>
      </Stack>
    </div>
  );

  const renderPanel = (): React.ReactElement | null => {
    if (PLACEHOLDER_ENDPOINTS.indexOf(endpoint) >= 0) return renderPlaceholder();
    if (endpoint === 'Anonymous') return <JokePanel transport={transport} httpClient={context.httpClient} />;
    if (endpoint === 'MS Graph (Explorer)') return <GraphExplorer graphClientFactory={context.msGraphClientFactory} />;
    if (!factory) return null;
    return <EventsPanel context={context} factory={factory} transport={transport} endpoint={endpoint} site={site} list={list} />;
  };

  return (
    <div
      className={`${styles.dataDemo} ${transport === 'SPFx' ? styles.transportSpfxActive : styles.transportPnpjsActive}`}
      data-automation-id="dataDemo-container-root"
    >
      <Stack tokens={stackTokens}>
        <div className={`${styles.pivotWrapper} ${styles.transportPivot}`}>
          <Pivot
            selectedKey={transport}
            onLinkClick={onTransportChanged}
            data-automation-id="dataDemo-pivot-transport"
          >
            <PivotItem headerText="SPFx" itemKey="SPFx" headerButtonProps={{ 'data-tab': 'spfx' }} />
            <PivotItem headerText="PnPjs" itemKey="PnPjs" headerButtonProps={{ 'data-tab': 'pnpjs' }} />
          </Pivot>
        </div>

        <div className={`${styles.pivotWrapper} ${styles.endpointPivot}`}>
          <Pivot
            selectedKey={endpoint}
            onLinkClick={onEndpointChanged}
            data-automation-id="dataDemo-pivot-endpoint"
          >
            <PivotItem headerText="Anonymous" itemKey="Anonymous" />
            <PivotItem headerText="SharePoint" itemKey="SharePoint" />
            <PivotItem headerText="MS Graph (SP)" itemKey="MS Graph (SP)" />
            {transport === 'SPFx' && <PivotItem headerText="MS Graph" itemKey="MS Graph (Explorer)" />}
            <PivotItem headerText="Azure Function" itemKey="Azure Function" />
            <PivotItem headerText="Entra App" itemKey="Entra App" />
          </Pivot>
        </div>

        <div className={styles.output}>
          {renderPanel()}
        </div>
      </Stack>
    </div>
  );
};

export default DataDemo;
