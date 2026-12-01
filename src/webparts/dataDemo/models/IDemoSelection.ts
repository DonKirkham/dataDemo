// ABOUTME: The two tab dimensions the web part demos — which library makes the call and what it calls —
// ABOUTME: plus the site the SharePoint-backed tabs operate on.

export type Transport = 'SPFx' | 'PnPjs';
export type Endpoint = 'SharePoint' | 'MS Graph (Explorer)' | 'MS Graph (SP)' | 'Anonymous' | 'Azure Function' | 'Entra App';

export interface ISiteInfo {
  url: string;
  id: string;
}
